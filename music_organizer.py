#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
music_organizer.py —— 歌曲整理工具

整理模板:  <输出根>/<歌手>/<专辑>/<歌手>-<歌名>.<扩展名>

设计原则（安全第一）
  1. 默认 dry-run：只生成「整理计划.csv」+「整理报告.txt」，不改动任何音乐文件。
  2. 加 --apply 才执行；默认「复制」原文件，只有再加 --move 才移动，永不删除源文件。
  3. 三级信息提取：音频标签 -> 文件名解析 -> 目录名推断，并在 CSV 中标出信息来源。
  4. 自动识别「歌手 - 歌名」和「歌名 - 歌手」两种命名顺序（基于全库搭配统计，无需外部数据）。
  5. 零第三方依赖；若已安装 mutagen，会自动启用以获得更好的标签识别率。

用法示例
  python music_organizer.py                                  # 预览全盘（默认 F:\\，输出到 F:\\音乐整理结果）
  python music_organizer.py --limit 200                     # 只预览前 200 首，快速试跑
  python music_organizer.py --root F:\\某合集 --out F:\\整理结果
  python music_organizer.py --apply                         # 正式执行（复制）
  python music_organizer.py --apply --move                  # 正式执行（移动，仍不删除任何文件）
  python music_organizer.py --album-source collection       # 专辑层统一用来源合集名
  # 推荐流程：先预览 -> Excel 里修正 歌手/专辑/歌名 三列 -> 按校正后的计划执行
  python music_organizer.py --from-csv F:\\整理报告\\整理计划.csv --apply
"""

import argparse
import csv
import os
import re
import shutil
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

# ---------------------------------------------------------------- 可选增强
try:
    from mutagen import File as MutagenFile
except ImportError:
    MutagenFile = None

AUDIO_EXTS = {
    '.mp3', '.flac', '.wav', '.m4a', '.aac', '.ape', '.wma', '.ogg',
    '.aif', '.aiff', '.alac', '.mp2', '.opus', '.dts',
}

# 扫描时跳过的目录（小写比较），避免系统/回收站/程序目录
EXCLUDE_DIRS = {
    '$recycle.bin', 'recycler', 'system volume information', '$360section',
    '360recyclebin', 'program files', 'program files (x86)', 'programdata',
    'windows', 'appdata', 'node_modules', '.git', '.workbuddy', 'temp',
    '360downloads', '360cloudenterprise', 'qqpcmgr', 'config.msi',
}

# 无意义标签值
JUNK_VALUES = {
    '', '-', 'unknown', 'unknown artist', 'unknown title', 'unknown album',
    'various artists', 'various', 'va', '群星', '未知', '未知艺术家',
    '未知专辑', '未知歌曲', '未知艺人', '无名', 'none', 'null', 'n/a',
}

# 音乐平台会把自己的名字写进 歌手/专辑/歌名 三个标签（酷我尤其常见：全写成 kuwo），
# 导致「标签优先」把原本正确的文件名覆盖掉。这类整站水印标签一律视为无效。
WATERMARK_TAG_VALUES = {
    'kuwo', 'kugou', 'qqmusic', 'netease', 'migu', '5sing', 'xiami',
    '酷我', '酷狗', '酷我音乐', '酷狗音乐', '网易云', '网易云音乐',
    'qq音乐', '咪咕音乐', '千千静听', '虾米音乐', '天天动听',
}


def is_watermark_tag(s):
    return str(s or '').strip().lower() in WATERMARK_TAG_VALUES


def is_watermark_pollution(artist, album, title):
    """歌手与歌名被写成同一个平台水印值即算污染（酷我 kuwo 那种）。

    专辑可以是正常的（如 kuwo/多糖芒果冰/kuwo），所以只要求歌手==歌名且为水印。
    单字段命中不算：例如歌名/合集里合法出现的「网易云」「酷我自制」等。
    """
    a = str(artist or '').strip().lower()
    t = str(title or '').strip().lower()
    return bool(a) and a == t and is_watermark_tag(a)

# 目录名中常见的"合集"特征词，用于判断某目录是不是专辑目录
COLLECTION_WORDS = (
    '合集', '全集', '系列', '大全', '首', '张', '无损', '榜单', '歌单',
    '车载', '排行榜', 'top', 'dts', '专辑', '曲库', '打包', '下载',
)

# 资源发布者常把广告写进 artist 标签，需要剔除
AD_WORDS = (
    '公众号', 'qq群', '微信群', '加群', '资源库', '资源分享', '资源站',
    'http', 'www.', '@', '微信', '整理', '出品', '搜集', '收集',
    '音乐网', '论坛', '群：', '群:', '下载', '发烧', '制作',
)

# 只剥离明确的音轨序号："01. " / "01、" / "01) " / "01 - "
# 不能误伤 "7 Years-..."、"100 Ways - ..."、"2021神级影视..." 这类以数字开头的歌名
TRACK_NO_RE = re.compile(
    r'^\s*(?:track\s*)?\d{1,3}\s*(?:\.|、|\)|\])\s*|^\s*\d{1,3}\s+[-–—－]\s+', re.I)
SEP_RE = re.compile(r'\s*[-–—－]\s*|\s+_\s+')
SPACED_SEP_RE = re.compile(r'\s+[-–—－]\s+')
INVALID_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
YEAR_JUNK_RE = re.compile(r'[\s\-–—]*(?:19|20)\d{2}[\s\-–—]*(?:flac|wav|ape|mp3)?\s*$', re.I)
FORMAT_JUNK_RE = re.compile(r'[\s\-–—]*(?:flac|wav|ape|mp3|320k|无损)\s*$', re.I)


# ---------------------------------------------------------------- 轻量标签读取（纯标准库）
def _synchsafe(b):
    return (b[0] << 21) | (b[1] << 14) | (b[2] << 7) | b[3]


HIGH_LATIN_RE = re.compile(r'[\u00a0-\u00ff]')
CJK_RE = re.compile(r'[\u4e00-\u9fff\u3400-\u4dbf]')
MOJIBAKE_RE = re.compile(r'[\u00a0-\u00ff]{4,}')

# 「10倍音质」「六倍音质」等推广标记（含中文数字）
BEI_WORD = r'(?:\d+|[一二三四五六七八九十百]+)\s*倍\s*音质'
BRACKET_PROMO_RE = re.compile(
    r'(?:【[^】]{0,40}?' + BEI_WORD + r'[^】]{0,40}?】'
    r'|\[[^\]]{0,40}?' + BEI_WORD + r'[^\]]{0,40}?\]'
    r'|（[^）]{0,40}?' + BEI_WORD + r'[^）]{0,40}?）'
    r'|\([^)]{0,40}?' + BEI_WORD + r'[^)]{0,40}?\))')
BARE_PROMO_RE = re.compile(r'\s*[-_—–·|]?\s*' + BEI_WORD + r'\s*[-_—–·|]?\s*')
EDGE_SEP_RE = re.compile(r'^[\s\-_—–·|.]+|[\s\-_—–·|.]+$')
# 歌手名前缀编号：数字(+可选分隔符)+姓名，如 0313.刘德华 / 016LKer林柯 / 8-朗诵
NUM_SERIAL_RE = re.compile(r'^(\d{1,5})([ \t._\-]*)(.+)$')
LATIN_NAME_RE = re.compile(r'[A-Za-z][A-Za-z0-9 ._&\'\-]{1,40}\Z')
# 资源站给歌手名加的字母编号前缀：「A 苏谭谭」「A苏谭谭」；仅当后面紧跟中文才删，
# 保护 C AllStar / A Little Love / A Fine Frenzy / A-Lin 等真实英文名
LETTER_PREFIX_RE = re.compile(r'^[Aa][ \t]*(?=[\u4e00-\u9fff])')
NUM_ONLY_RE = re.compile(r'^[\d\s._\-]+$')
# 真实存在的、以数字开头/纯数字的艺人名，绝不能当编号删掉
NUM_ARTIST_WHITELIST = {
    '5566', '911', '001', '002', '1k', '2r', '10cm', '24kgoldn', '183club',
    '7paste', '80madeit', '29fj', '4 in love', '4young brothers',
    '4young brothers_azbaby_z20', '5-uzi', '947.ash',
    '3d全景环绕【hoaprox', '3d立体环绕【千年等一回】', '3d立体环绕【护花使者】',
}
# 全库已知歌手词典（小写），用于确认「数字+英文」中的编号
ARTIST_LEXICON = set()
# 原目录或文件名含 DJ -> 统一归入顶层 DJ 文件夹
DJ_RE = re.compile(r'dj', re.I)
DJ_FOLDER = 'DJ'
# 歌手无法确定时，文件名不加「未知歌手-」前缀，保持原歌名
UNKNOWN_ARTISTS = {'未知歌手', '未知', '未知艺人', 'unknown', ''}


def set_artist_lexicon(names):
    """用当前批次里「不以数字开头」的歌手名构建词典，供编号前缀判定使用。"""
    ARTIST_LEXICON.clear()
    for n in names:
        n = str(n or '').strip().lower()
        if n and not n[0].isdigit():
            ARTIST_LEXICON.add(n)


def is_dj_source(src):
    """原目录或文件名中出现 DJ 字样（不区分大小写）。"""
    return bool(src and DJ_RE.search(src))


def target_stem(artist, title):
    if str(artist or '').strip().lower() in UNKNOWN_ARTISTS:
        return title
    return artist + '-' + title


def target_base(out_root, artist, album, title, src, top=''):
    """目标路径（不含扩展名）：顶层目录 DJ 优先，其余按 歌手/专辑/歌手-歌名。

    「顶层目录」列只在值为 DJ 时生效（可人工把某行标为 DJ）；其余一律用歌手名，
    这样歌手列改动后目录名会同步更新，不会残留旧名。
    """
    top = DJ_FOLDER if (str(top or '').strip() == DJ_FOLDER or is_dj_source(src)) else artist
    return os.path.join(out_root, top, album, target_stem(artist, title))


def strip_promo(s):
    """去掉「N倍音质」推广标记及其连带的分隔符。"""
    if not s:
        return s
    s, n = BRACKET_PROMO_RE.subn(' ', s)
    s, m = BARE_PROMO_RE.subn(' ', s)
    if n == 0 and m == 0:
        return s  # 没有推广标记时，不要动原本合法的首尾分隔符
    s = re.sub(r'\s{2,}', ' ', s)
    return EDGE_SEP_RE.sub('', s.strip()).strip()


def strip_artist_num_prefix(s):
    """去掉歌手名前的榜单/音轨编号，如 0313.刘德华 -> 刘德华。

    只在「剩余部分像人名」时才删：含中文、命中全库歌手词典、或为英文姓名；
    并以白名单保护 1K / 5566 / 10CM / 24kGoldn / 3D立体环绕 等真名。
    """
    if not s:
        return s
    if s.strip().lower() in NUM_ARTIST_WHITELIST:
        return s
    m = NUM_SERIAL_RE.match(s)
    if not m:
        return s
    digits, sep, rest = m.group(1), m.group(2), m.group(3).strip()
    if not rest or rest[0].isdigit():
        return s
    has_cjk = bool(CJK_RE.search(rest))
    ok = ((has_cjk and (len(digits) >= 2 or bool(sep)))
          or rest.lower() in ARTIST_LEXICON
          or (len(digits) >= 2 and LATIN_NAME_RE.fullmatch(rest)))
    return rest if ok else s


def clean_text_field(kind, s):
    """统一的字段清洗：乱码修复 + 去推广标记 + 歌手编号前缀。"""
    t = strip_promo(fix_mojibake(str(s or '')))
    if kind == '歌手':
        t = strip_artist_num_prefix(t)
        t = LETTER_PREFIX_RE.sub('', t).strip()
        if not t or (NUM_ONLY_RE.fullmatch(t) and t not in NUM_ARTIST_WHITELIST):
            return '未知歌手'
    elif kind == '歌名' and not t:
        return '未知歌名'
    elif kind == '专辑' and not t:
        return '未知专辑'
    return t


def fix_mojibake(s):
    """修复 GBK/UTF-8 字节被按 Latin-1 解读造成的乱码（如 ¾Ã°®ÒôÀÖÍø -> 久爱音乐网）。

    只处理"连续 4 个以上高位 Latin-1 字符"的串，避免误伤 expérgo / Revelación /
    Björk 这类正常的重音字母文本。
    """
    if not s or not MOJIBAKE_RE.search(s):
        return s
    try:
        raw = s.encode('latin-1')
    except UnicodeEncodeError:
        return s
    high_count = len(HIGH_LATIN_RE.findall(s))

    def acceptable(t, base):
        if '\ufffd' in t or any(ord(c) < 32 for c in t):
            return False
        if len(CJK_RE.findall(t)) < 2:
            return False
        # 允许残留少量中文标点（如 GBK A1A4 -> "·"），但不允许大片 Latin-1 字母
        return len(HIGH_LATIN_RE.findall(t)) <= max(1, base // 4)

    for enc in ('gb18030', 'utf-8'):
        try:
            t = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        if acceptable(t, high_count):
            return t

    # 整串解不开时（混有软连字符等非法 GBK 字节），逐段修复
    def repl(m):
        seg = m.group(0)
        try:
            b = seg.encode('latin-1')
        except UnicodeEncodeError:
            return seg
        for enc in ('gb18030', 'utf-8'):
            try:
                t = b.decode(enc)
            except UnicodeDecodeError:
                continue
            if acceptable(t, len(HIGH_LATIN_RE.findall(seg))):
                return t
        return seg

    return MOJIBAKE_RE.sub(repl, s)


def _decode_id3_text(raw):
    if not raw:
        return ''
    enc, body = raw[0], raw[1:]
    codecs = {0: 'latin-1', 1: 'utf-16', 2: 'utf-16-be', 3: 'utf-8'}
    try:
        text = body.decode(codecs.get(enc, 'latin-1'), 'replace').strip('\x00 ').strip()
        return fix_mojibake(text) if enc == 0 else text
    except (UnicodeError, LookupError):
        return ''


def _id3_frames(f, offset):
    """读取 ID3v2 标签中的 TPE1/TALB/TIT2（含 v2.2 的 TP1/TAL/TT2）。"""
    out = {}
    try:
        f.seek(offset)
        head = f.read(10)
        if len(head) < 10 or head[:3] != b'ID3':
            return out
        ver = head[3]
        size = _synchsafe(head[6:10])
        if size <= 0 or size > 8 * 1024 * 1024:
            return out
        data = f.read(size)
        id_len, head_len = (3, 6) if ver == 2 else (4, 10)
        id_map = {b'TP1': 'artist', b'TAL': 'album', b'TT2': 'title',
                  b'TPE1': 'artist', b'TALB': 'album', b'TIT2': 'title'}
        pos = 0
        while pos + head_len <= len(data):
            fid = data[pos:pos + id_len]
            if not fid or fid[0] == 0:
                break
            if ver == 2:
                fsize = int.from_bytes(data[pos + 3:pos + 6], 'big')
            else:
                raw = data[pos + 4:pos + 8]
                fsize = _synchsafe(raw) if ver == 4 else int.from_bytes(raw, 'big')
            if fsize <= 0 or pos + head_len + fsize > len(data):
                break
            key = id_map.get(fid)
            if key and key not in out:
                text = _decode_id3_text(data[pos + head_len:pos + head_len + fsize])
                if text:
                    out[key] = text
            pos += head_len + fsize
    except (OSError, ValueError, IndexError):
        pass
    return out


def _flac_tags(f):
    out = {}
    try:
        f.seek(0)
        if f.read(4) != b'fLaC':
            return out
        while True:
            h = f.read(4)
            if len(h) < 4:
                break
            last = bool(h[0] & 0x80)
            typ = h[0] & 0x7F
            length = int.from_bytes(h[1:4], 'big')
            if typ == 4:  # VORBIS_COMMENT
                data = f.read(length)
                p = 0
                if len(data) < 8:
                    break
                vendor_len = int.from_bytes(data[p:p + 4], 'little')
                p += 4 + vendor_len
                count = int.from_bytes(data[p:p + 4], 'little')
                p += 4
                key_map = {'ARTIST': 'artist', 'ALBUM': 'album', 'TITLE': 'title'}
                for _ in range(min(count, 500)):
                    if p + 4 > len(data):
                        break
                    n = int.from_bytes(data[p:p + 4], 'little')
                    p += 4
                    if p + n > len(data):
                        break
                    line = data[p:p + n].decode('utf-8', 'replace')
                    p += n
                    if '=' in line:
                        k, v = line.split('=', 1)
                        key = key_map.get(k.upper())
                        if key and key not in out and v.strip():
                            out[key] = v.strip()
                break
            f.seek(length, 1)
            if last:
                break
    except (OSError, ValueError, IndexError):
        pass
    return out


def _wav_tags(f):
    out = {}
    try:
        f.seek(0)
        if f.read(4) != b'RIFF':
            return out
        f.seek(8)
        while True:
            h = f.read(8)
            if len(h) < 8:
                break
            cid, size = h[:4], int.from_bytes(h[4:8], 'little')
            start = f.tell()
            if cid.lower() in (b'id3 ', b'id3'):
                out.update(_id3_frames(f, start))
                break
            if size <= 0:
                break
            f.seek(start + size + (size & 1))
    except (OSError, ValueError):
        pass
    return out


def _atoms(f, start, end, depth=0):
    """遍历 MP4 atoms（只用于查找 moov/udta/meta/ilst）。"""
    if depth > 6 or end - start < 8:
        return
    f.seek(start)
    p = start
    while p + 8 <= end:
        f.seek(p)
        h = f.read(8)
        if len(h) < 8:
            return
        size = int.from_bytes(h[:4], 'big')
        typ = h[4:8]
        if size == 1:
            ext = f.read(8)
            if len(ext) < 8:
                return
            size = int.from_bytes(ext, 'big')
            body = p + 16
        else:
            body = p + 8
        if size < 8 or p + size > end + 8:
            return
        yield typ, body, p + size
        if typ in (b'moov', b'udta', b'meta', b'ilst', b'trak'):
            skip = 4 if typ == b'meta' else 0
            yield from _atoms(f, body + skip, p + size, depth + 1)
        p += size


def _mp4_tags(f):
    out = {}
    key_map = {b'\xa9ART': 'artist', b'\xa9alb': 'album', b'\xa9nam': 'title',
               b'aART': 'artist'}
    try:
        f.seek(0, 2)
        total = f.tell()
        for typ, body, end in _atoms(f, 0, total):
            if typ != b'ilst':
                continue
            for sub, sub_body, sub_end in _atoms(f, body, end):
                key = key_map.get(sub)
                if not key or key in out:
                    continue
                for dt, data_body, data_end in _atoms(f, sub_body, sub_end):
                    if dt == b'data' and data_end - data_body >= 8:
                        f.seek(data_body + 8)
                        text = f.read(min(data_end - data_body - 8, 1024))
                        text = text.decode('utf-8', 'replace').strip('\x00 ').strip()
                        if text:
                            out[key] = text
                        break
    except (OSError, ValueError):
        pass
    return out


def read_tags(path):
    """读取 artist/album/title；优先 mutagen，缺失时用内置解析器补齐。"""
    out = {}
    if MutagenFile is not None:
        try:
            m = MutagenFile(path, easy=True)
            if m is not None and m.tags:
                for k in ('artist', 'album', 'title'):
                    v = m.tags.get(k)
                    if v:
                        out[k] = str(v[0] if isinstance(v, (list, tuple)) else v).strip()
        except Exception:
            pass
    try:
        with open(path, 'rb') as f:
            head = f.read(12)
            ext = os.path.splitext(path)[1].lower()
            f.seek(0)
            extra = {}
            if head[:3] == b'ID3' or ext in ('.mp3', '.wma', '.aif', '.aiff'):
                extra = _id3_frames(f, 0)
            elif head[:4] == b'fLaC' or ext == '.flac':
                extra = _flac_tags(f)
            elif head[:4] == b'RIFF':
                extra = _wav_tags(f)
            elif ext in ('.m4a', '.aac', '.alac', '.mp4'):
                extra = _mp4_tags(f)
            for k, v in extra.items():
                out.setdefault(k, v)
    except OSError:
        pass
    # 三个标签全是同一个平台水印（酷我 kuwo 那种）时整体丢弃，回退到文件名解析
    if is_watermark_pollution(out.get('artist'), out.get('album'), out.get('title')):
        out = {}
    return {k: v.strip() for k, v in out.items()
            if v and v.strip() and v.strip().lower() not in JUNK_VALUES}


# ---------------------------------------------------------------- 文本清洗与解析
def clean(s, fallback='未知', maxlen=80):
    # 文件名/目录名里也可能自带乱码，统一在清洗入口修复
    s = fix_mojibake(unicodedata.normalize('NFC', str(s or '')))
    s = INVALID_RE.sub('_', s)
    s = re.sub(r'\s+', ' ', s).strip()
    s = s.strip(' .')
    s = s[:maxlen].strip(' .')
    return s or fallback


def main_artist(s):
    """多歌手取第一位作为目录/文件名主歌手，避免目录爆炸。"""
    parts = re.split(r'\s*(?:&|/|；|;|、|,|，|\+|\s+feat\.?\s+|\s+ft\.?\s+)\s*', s, flags=re.I)
    for p in parts:
        p = re.sub(r'\s*\(.*?\)\s*', '', p).strip()
        if p and p.lower() not in JUNK_VALUES:
            return p
    return clean(s, '未知歌手')


def strip_track_no(stem):
    return TRACK_NO_RE.sub('', stem).strip()


def split_name(stem):
    """把 'A - B' 切成 [A, B]；优先带空格的分隔符，减少误切 Anti-Hero 之类。"""
    candidates = list(SPACED_SEP_RE.finditer(stem)) or list(SEP_RE.finditer(stem))
    for m in candidates:
        left, right = stem[:m.start()].strip(), stem[m.end():].strip()
        if not left or not right:
            continue
        if not SPACED_SEP_RE.search(m.group(0)):
            # 无空格的 "-" 容易误切 Anti-Hero / Jay-Z 这类单词
            if (re.fullmatch(r'[A-Za-z]+', left) and re.fullmatch(r'[A-Za-z]+', right)):
                continue
            if len(left) < 2 or len(right) < 2:
                continue
        return [left, right]
    return []


def build_vocab(pairs):
    """统计每个片段搭配过的"另一半"数量：歌手通常搭配多首歌，歌名搭配的歌手很少。

    片段先去前导序号再统计，使「583降央卓玛 / 584降央卓玛」归并为同一歌手。
    """
    partners = defaultdict(set)
    for _, a, b in pairs:
        a, b = strip_serial_for_lookup(a), strip_serial_for_lookup(b)
        partners[a].add(b)
        partners[b].add(a)
    return {k: len(v) for k, v in partners.items()}


def looks_like_album_dir(name):
    low = name.lower()
    if len(name) <= 2 or re.fullmatch(r'(cd|disc|disk)\s*\d+', low):
        return False
    if any(w in low for w in COLLECTION_WORDS) and len(name) > 12:
        return False
    return True


def clean_dir_name(name):
    s = YEAR_JUNK_RE.sub('', name)
    s = FORMAT_JUNK_RE.sub('', s)
    return s.strip(' -_')


def rebuild_from_source(src):
    """标签是平台水印时，从源文件路径重建 (歌手, 专辑, 歌名)。

    利用两点：文件名几乎都是「歌手 - 歌名」；这批文件的父目录是
    「歌手 - 专辑 - 年份 Flac」。用父目录里的歌手名判定文件名哪一侧是歌手，
    避免把反序命名切错。返回的三项已经过 clean 清洗。
    """
    stem = strip_track_no(os.path.splitext(os.path.basename(src))[0])
    parts = split_name(stem)
    parent = os.path.basename(os.path.dirname(src))
    d = split_name(clean_dir_name(parent))
    dir_artist = d[0] if d else ''
    if len(parts) == 2:
        left, right = parts
        da = re.sub(r'[\s\-_.,，、&]', '', dir_artist).lower()
        in_left = bool(da) and da in re.sub(r'[\s\-_.,，、&]', '', left).lower()
        in_right = bool(da) and da in re.sub(r'[\s\-_.,，、&]', '', right).lower()
        artist, title = (right, left) if (in_right and not in_left) else (left, right)
    else:
        artist, title = dir_artist, stem
    album = d[1] if len(d) >= 2 else clean_dir_name(parent)
    return (clean(clean_text_field('歌手', artist), '未知歌手'),
            clean(clean_text_field('专辑', album), '未知专辑', 70),
            clean(clean_text_field('歌名', title), '未知歌名'))


# DTS 合集的结构：目录名「DTS-CD-编号：歌手《专辑》」，文件名「音轨号 + 歌名」。
# 与常规「歌手 - 歌名」不同，需要专门解析，否则会全部落到「未知歌手」。
DTS_DIR_RE = re.compile(r'^DTS-CD-\d+\s*[：:]\s*(.+?)\s*《(.+?)》\s*$', re.I)
# 音轨号：01 / 01. / 01． / 01、 / 01， / 01- / O9．（字母 O 误写成 0）
DTS_TRACK_RE = re.compile(
    r'^\s*(?:\d{1,3}|O\d{1,2})\s*[.．、，,、\-－_) ]\s*', re.I)


def parse_dts_source(src):
    """解析 DTS 合集路径，返回 (歌手, 专辑, 歌名) 或 None（非 DTS 结构）。

    目录名提供歌手与专辑，文件名去掉音轨号后即歌名。
    """
    parent = os.path.basename(os.path.dirname(src))
    m = DTS_DIR_RE.match(parent.strip())
    if not m:
        return None
    artist, album = m.group(1).strip(), m.group(2).strip()
    stem = os.path.splitext(os.path.basename(src))[0]
    title = DTS_TRACK_RE.sub('', stem).strip()
    title = title or stem
    return (clean(clean_text_field('歌手', main_artist(artist)), '未知歌手'),
            clean(clean_text_field('专辑', album), '未知专辑', 70),
            clean(clean_text_field('歌名', title), '未知歌名'))


def collect_tags(files):
    cache = {}
    for i, p in enumerate(files, 1):
        cache[p] = read_tags(p)
        if len(files) > 2000 and i % 2000 == 0:
            print('  已读取标签 %d/%d ...' % (i, len(files)), flush=True)
    return cache


def _ad_like(s):
    low = s.lower()
    return any(w in low for w in AD_WORDS)


def _artist_in_name(artist, stem):
    a = re.sub(r'[\s\-_.,，、&]', '', artist).lower()
    b = re.sub(r'[\s\-_.,，、&]', '', stem).lower()
    if not a:
        return False
    if a in b:
        return True
    first = re.split(r'[,，、&;/]', artist)[0].strip().lower()
    return len(first) >= 2 and re.sub(r'\s', '', first) in b


def detect_junk_artists(cache):
    """识别被写成 artist 的资源发布者/广告名。"""
    total, mismatch = Counter(), Counter()
    for p, t in cache.items():
        a = t.get('artist', '')
        if not a:
            continue
        total[a] += 1
        if not _artist_in_name(a, strip_track_no(Path(p).stem)):
            mismatch[a] += 1
    # 广告词直接判定；纯统计兜底时加严，避免误伤"01 - 曲名.flac"这类专辑里的正常歌手标签
    return {a for a, n in total.items()
            if (n >= 3 and _ad_like(a))
            or (n >= 15 and mismatch[a] == n and len(a) > 25)}


def build_artist_lexicon(cache, pairs, vocab, junk):
    """全局已知歌手词典：来自可信标签 + 与标签互相印证的文件名片段 + 高频搭配片段。

    返回 set，兼容原有 is_known_artist / strip_artist_num_prefix 的用法。
    带权重的版本另见 ARTIST_LEXICON_WEIGHT。
    """
    lex = set()
    for p, t in cache.items():
        a = t.get('artist', '')
        if a and a not in junk:
            lex.add(a.lower())
            lex.add(main_artist(clean(a, '未知歌手')).lower())
    for p, a, b in pairs:
        ta = cache.get(p, {}).get('artist', '')
        if ta and ta not in junk and _artist_in_name(ta, a):
            lex.add(strip_serial_for_lookup(a).lower())
            lex.add(main_artist(clean(a, '未知歌手')).lower())
    for name, score in vocab.items():
        if score >= 4 and len(name) <= 30:
            lex.add(name.lower())
    return lex


def build_artist_weights(cache, pairs, junk):
    """全库歌手权重：片段作为歌手侧出现的次数（含序号变体归一化）。

    用于正反序判定的强信号——同一歌手在多首歌里反复出现，权重高；
    歌名通常只出现一次，权重低。返回 {归一化小写名: 出现次数}。
    """
    w = Counter()
    for p, t in cache.items():
        a = t.get('artist', '')
        if a and a not in junk:
            w[strip_serial_for_lookup(clean(a, '未知歌手')).lower()] += 3
    # 目录内反复出现的一侧：同一目录里作为某片段反复配对的片段，是歌手
    by_dir = defaultdict(Counter)
    for p, a, b in pairs:
        by_dir[os.path.dirname(p)][a] += 1
        by_dir[os.path.dirname(p)][b] += 1
    for d, cnt in by_dir.items():
        for name, n in cnt.items():
            if n >= 2:
                w[strip_serial_for_lookup(name).lower()] += n
    return w


def build_album_votes(cache, junk):
    """专辑名 -> 最可能的歌手（用于只有歌名、无歌手信息的文件兜底）。"""
    votes = defaultdict(Counter)
    for t in cache.values():
        a, al = t.get('artist', ''), t.get('album', '')
        if a and al and a not in junk:
            votes[clean(al, '', 70).lower()][main_artist(clean(a, '', 60))] += 1
    return {k: v.most_common(1)[0][0] for k, v in votes.items() if k and v}


def strip_serial_for_lookup(s):
    """查询歌手词典前去掉前导榜单/音轨序号：583降央卓玛 -> 降央卓玛。

    比 strip_artist_num_prefix 更宽松（那函数要求命中词典或中文+分隔符），
    这里只做无损的序号剥离供查词典用，不改动实际输出的字段。
    保护 NUM_ARTIST_WHITELIST 里的真实数字艺人名。
    """
    s = str(s or '').strip()
    if not s or s.lower() in NUM_ARTIST_WHITELIST:
        return s
    m = NUM_SERIAL_RE.match(s)
    if not m:
        return s
    digits, sep, rest = m.group(1), m.group(2), m.group(3).strip()
    if not rest or rest[0].isdigit():
        return s
    # rest 需像人名：中文开头（如 降央卓玛）、带分隔符（016.LKer）、或纯英文姓名。
    # 排除「3D环绕」「24kGoldn」这类字母+中文/数字的格式词与真名。
    if sep or LATIN_NAME_RE.fullmatch(rest):
        return rest
    if re.match(r'^[\u4e00-\u9fff\u3400-\u4dbf]', rest):  # 以中文开头
        return rest
    return s


def is_known_artist(s, lex):
    s = s.lower().strip()
    if not s:
        return False
    key = strip_serial_for_lookup(s).lower()
    if key in lex:
        return True
    # 多人名：任一片段（同样去序号）命中即可
    for x in re.split(r'[,，、&;/]', key):
        x = x.strip()
        if x and (x in lex or strip_serial_for_lookup(x).lower() in lex):
            return True
    return False


def artist_weight(s, weights):
    """取片段（去序号）在全库的歌手权重；多人名取最大片段权重。"""
    key = strip_serial_for_lookup(s).lower()
    if not key:
        return 0
    parts = [x.strip() for x in re.split(r'[,，、&;/]', key) if x.strip()]
    return max([weights.get(p, 0) for p in parts] or [weights.get(key, 0)])


def looks_artist_list(s):
    """'王力宏,谭维维' / 'Justin Bieber、Ludacris' 这类多人名一般是歌手侧。"""
    parts = re.split(r'[,，、&]', s)
    return (2 <= len(parts) <= 5 and len(s) <= 60
            and all(2 <= len(x.strip()) <= 30 for x in parts))


def artist_likelihood(s, lex):
    """粗判一个片段像不像艺人名（歌名通常更长、含括号/版本/feat 等）。"""
    v = 0
    if len(s) <= 20:
        v += 1
    if len(s.split()) <= 3:
        v += 1
    if not re.search(r'[()（）\[\]?？!！~]', s):
        v += 1
    if not re.search(r'feat|cover|live|remix|version|ver\.|伴奏|版|电台|ost|dj', s, re.I):
        v += 1
    if is_known_artist(s, lex):
        v += 3
    if looks_artist_list(s):
        v += 2
    if len(s) > 30:
        v -= 2
    if re.search(r'\s(feat|cover|OST|Live)', s, re.I):
        v -= 2
    return v


def build_dir_order(pairs):
    """目录级弱信号：重复出现的一侧通常是歌手（同一歌手有多首歌）。"""
    by_dir = defaultdict(list)
    for p, a, b in pairs:
        by_dir[os.path.dirname(p)].append((a, b))
    out = {}
    for d, items in by_dir.items():
        if len(items) < 5:
            continue
        rep_l = 1 - len({x[0] for x in items}) / len(items)
        rep_r = 1 - len({x[1] for x in items}) / len(items)
        if rep_r - rep_l > 0.12:
            out[d] = 'reverse'
        elif rep_l - rep_r > 0.12:
            out[d] = 'normal'
    return out


def infer_album_and_artist(rel_parts, top, vocab, artist_hint):
    """从目录层级推断专辑与歌手。rel_parts = 相对 root 的路径各段（含文件名）。"""
    parent = rel_parts[-2] if len(rel_parts) >= 2 else top
    dir_artist, dir_album = '', ''
    if parent != top and looks_like_album_dir(parent):
        d = split_name(clean_dir_name(parent))
        if d and (vocab.get(d[0], 0) >= 2 or (artist_hint and d[0] == artist_hint)):
            dir_artist, dir_album = d[0], clean_dir_name(d[1])
        else:
            dir_album = clean_dir_name(parent)
    return dir_artist, dir_album


# ---------------------------------------------------------------- 扫描
def scan_files(root, exclude_abs):
    result = []

    def walk(d):
        try:
            entries = list(os.scandir(d))
        except OSError:
            return
        for e in entries:
            try:
                if e.is_dir(follow_symlinks=False):
                    low = e.name.lower()
                    if low in EXCLUDE_DIRS or os.path.normcase(os.path.abspath(e.path)) in exclude_abs:
                        continue
                    walk(e.path)
                elif e.is_file(follow_symlinks=False):
                    if os.path.splitext(e.name)[1].lower() in AUDIO_EXTS:
                        result.append(e.path)
            except OSError:
                continue

    walk(root)
    return sorted(result)


# ---------------------------------------------------------------- 生成计划
def make_plan(files, root, out_root, album_source, ctx):
    vocab, pair_map, cache = ctx['vocab'], ctx['pairs'], ctx['cache']
    junk, lex = ctx['junk'], ctx['lex']
    artist_weights = ctx.get('artist_weights', {})
    album_votes, dir_order = ctx['album_votes'], ctx['dir_order']

    rows = []
    used_targets = {}
    for idx, src in enumerate(files, 1):
        # 剔除被判定为"资源发布者"的 artist 标签
        tags = {k: v for k, v in cache.get(src, {}).items()
                if not (k == 'artist' and v in junk)}
        rel = os.path.relpath(src, root)
        rel_parts = Path(rel).parts
        top = (rel_parts[0] if len(rel_parts) > 1
               else (os.path.basename(root.rstrip('\\/')) or '未分类'))
        ext = os.path.splitext(src)[1].lower()
        stem = strip_track_no(Path(src).stem)

        artist, title, album, source = '', '', '', ''

        # 0) DTS 合集专用解析（目录名「歌手《专辑》」+ 文件名「音轨号 歌名」）
        dts = parse_dts_source(src) if ext == '.dts' else None
        if dts:
            artist, album, title, source = dts[0], dts[1], dts[2], 'DTS目录解析'

        # 1) 文件名解析（多重信号判定「歌手 - 歌名」还是「歌名 - 歌手」）
        if not dts and src in pair_map:
            left, right = pair_map[src]
            # 查词典/算权重前先剥前导序号（583降央卓玛 -> 降央卓玛），
            # 避免「序号紧贴歌手名」时查不到导致正反序判反。
            kl, kr = is_known_artist(left, lex), is_known_artist(right, lex)
            ll, lr = looks_artist_list(left), looks_artist_list(right)
            sl = vocab.get(strip_serial_for_lookup(left).lower(), 0)
            sr = vocab.get(strip_serial_for_lookup(right).lower(), 0)
            wl, wr = artist_weight(left, artist_weights), artist_weight(right, artist_weights)
            order = dir_order.get(os.path.dirname(src), '')
            # 权重需拉开明显差距才作为强信号，避免误伤两边都常见的情况
            wdiff = wr - wl
            if kl and not kr:
                artist, title, source = left, right, '文件名(正序·词典)'
            elif kr and not kl:
                artist, title, source = right, left, '文件名(反序·词典)'
            elif wdiff >= 3:
                artist, title, source = right, left, '文件名(反序·歌手权重)'
            elif wdiff <= -3:
                artist, title, source = left, right, '文件名(正序·歌手权重)'
            elif lr and not ll:
                artist, title, source = right, left, '文件名(反序·多人名)'
            elif ll and not lr:
                artist, title, source = left, right, '文件名(正序·多人名)'
            elif sr > sl + 1 and sr >= 3:
                artist, title, source = right, left, '文件名(反序·搭配统计)'
            elif sl > sr + 1 and sl >= 3:
                artist, title, source = left, right, '文件名(正序·搭配统计)'
            elif artist_likelihood(right, lex) - artist_likelihood(left, lex) >= 2:
                artist, title, source = right, left, '文件名(反序·相似度)'
            elif artist_likelihood(left, lex) - artist_likelihood(right, lex) >= 2:
                artist, title, source = left, right, '文件名(正序·相似度)'
            elif order == 'reverse':
                artist, title, source = right, left, '文件名(反序·目录倾向)'
            else:
                artist, title, source = left, right, '文件名(正序)'

        # 2) 标签优先覆盖（广告型 artist 已在上面剔除；DTS 不走标签）
        tag_artist, tag_title = tags.get('artist', ''), tags.get('title', '')
        if not dts:
            if tag_artist and tag_title:
                artist, title, source = tag_artist, tag_title, '音频标签'
            elif tag_artist and not artist:
                artist, source = tag_artist, '音频标签+文件名'
            elif tag_title and not title:
                title = tag_title
                source = '音频标签+文件名' if source else '音频标签'

        # 3) 目录名推断（DTS 已由专用解析提供歌手/专辑/歌名，跳过）
        dir_artist, dir_album = ('', '') if dts else infer_album_and_artist(
            rel_parts, top, vocab, artist)
        if not dts:
            if not artist and dir_artist:
                artist = dir_artist
                source = (source + '+目录') if source else '目录名'
            if not title:
                title = stem
                source = (source + '+原名') if source else '原文件名'

        artist = clean(clean_text_field('歌手', main_artist(clean(artist, '未知歌手'))), '未知歌手')
        title = clean(clean_text_field('歌名', title), '未知歌名')

        # 3.5) 专辑名 -> 歌手 投票兜底（适用于只有歌名、无任何歌手信息的文件）
        if not dts and artist == '未知歌手':
            guess = album_votes.get(clean(
                tags.get('album', '') or dir_album or top, '', 70).lower())
            if guess:
                artist, source = clean(guess, '未知歌手'), (source + '+专辑投票')

        # 4) 专辑来源（DTS 的专辑已在专用解析中从《》取得，不受 --album-source 影响）
        if not dts:
            if album_source == 'tag':
                album = tags.get('album', '') or '未知专辑'
            elif album_source == 'dir':
                album = dir_album or (rel_parts[-2] if len(rel_parts) >= 2 else top)
            elif album_source == 'collection':
                album = top
            elif album_source == 'unknown':
                album = '未知专辑'
            else:  # auto
                album = tags.get('album', '') or dir_album or top or '未知专辑'
        album = clean(clean_text_field('专辑', album), '未知专辑', maxlen=70)

        # 5) Windows 路径长度保护
        while len(target_base(out_root, artist, album, title, src) + ext) > 240:
            if len(title) > 20:
                title = title[:-5].rstrip(' ._-')
            elif len(album) > 20:
                album = album[:-5].rstrip(' ._-')
            elif len(artist) > 10:
                artist = artist[:-3].rstrip(' ._-')
            else:
                break

        base = target_base(out_root, artist, album, title, src)
        target = base + ext
        n = 2
        # 绝不覆盖任何已存在文件：本批次目标冲突或磁盘同名不同内容，一律加序号
        while os.path.normcase(target) in used_targets or (
                os.path.exists(target) and
                os.path.getsize(target) != os.path.getsize(src)):
            target = '%s (%d)%s' % (base, n, ext)
            n += 1
        used_targets[os.path.normcase(target)] = src
        status = '已存在(大小相同,跳过)' if os.path.exists(target) else '待处理'

        rows.append({
            '序号': idx,
            '源文件': src,
            '目标文件': target,
            '顶层目录': DJ_FOLDER if is_dj_source(src) else '',
            '歌手': artist,
            '专辑': album,
            '歌名': title,
            '信息来源': source,
            '标签歌手': tags.get('artist', ''),
            '标签专辑': tags.get('album', ''),
            '标签歌名': tags.get('title', ''),
            '状态': status,
        })
    return rows


# ---------------------------------------------------------------- 输出
FIELDS = ['序号', '源文件', '目标文件', '顶层目录', '歌手', '专辑', '歌名', '信息来源',
          '标签歌手', '标签专辑', '标签歌名', '状态']


def write_report(rows, report_dir, applied, mode, out_root=''):
    os.makedirs(report_dir, exist_ok=True)
    csv_path = os.path.join(report_dir, '整理计划.csv')
    txt_path = os.path.join(report_dir, '整理报告.txt')
    with open(csv_path, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        w.writerows(rows)

    src_stat = Counter(r['信息来源'] for r in rows)
    artist_stat = Counter(r['歌手'] for r in rows)
    album_stat = Counter(r['专辑'] for r in rows)
    lines = [
        '歌曲整理报告' + ('（已执行）' if applied else '（仅预览，未改动任何文件）'),
        '=' * 60,
        '音频文件总数 : %d' % len(rows),
        '整理后歌手数 : %d' % len(artist_stat),
        '整理后专辑数 : %d' % len(album_stat),
        '归入 DJ 目录 : %d' % sum(1 for r in rows if r.get('顶层目录') == DJ_FOLDER),
        '输出根目录   : %s' % out_root,
        '执行模式     : %s' % (('移动' if mode == 'move' else '复制') if applied else '不执行'),
        '',
        '-- 信息来源分布 --',
    ]
    lines += ['  %-22s %d' % (k, v) for k, v in src_stat.most_common()]
    lines += ['', '-- 歌手 TOP 20 --']
    lines += ['  %-22s %d' % (k, v) for k, v in artist_stat.most_common(20)]
    lines += ['', '-- 专辑 TOP 20 --']
    lines += ['  %-22s %d' % (k, v) for k, v in album_stat.most_common(20)]
    lines += ['', '完整逐条计划见：整理计划.csv']
    with open(txt_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    return csv_path, txt_path, src_stat


def load_plan_csv(path, out_root):
    """读取（可能已被人工核对/修改过的）计划 CSV，按 歌手/专辑/歌名 重建目标路径。"""
    rows = []
    used = set()
    with open(path, encoding='utf-8-sig', newline='') as f:
        for r in csv.DictReader(f):
            if not r.get('源文件'):
                continue
            ext = os.path.splitext(r['源文件'])[1].lower()
            artist = clean(r.get('歌手', ''), '未知歌手')
            album = clean(r.get('专辑', ''), '未知专辑', 70)
            title = clean(r.get('歌名', ''), '未知歌名')
            forced = str(r.get('顶层目录', '')).strip() == DJ_FOLDER
            r['顶层目录'] = DJ_FOLDER if (forced or is_dj_source(r['源文件'])) else ''
            base = target_base(out_root, artist, album, title, r['源文件'],
                               DJ_FOLDER if forced else '')
            dst = base + ext
            n = 2
            while os.path.normcase(dst) in used:
                dst = '%s (%d)%s' % (base, n, ext)
                n += 1
            used.add(os.path.normcase(dst))
            r['目标文件'] = dst
            r['状态'] = '待处理'
            rows.append(r)
    return rows


def fix_plan_csv(path, out_root, output_path=None):
    """修复已有计划 CSV 中的乱码（歌手/专辑/歌名 + 目标文件）。

    output_path 为空时原位写回（自动备份 .bak）；指定时另存新文件，不动原文件，
    适用于原 CSV 正被编辑器占用而锁定的情况。
    """
    with open(path, encoding='utf-8-sig', newline='') as f:
        rd = csv.DictReader(f)
        fields = list(rd.fieldnames or [])
        rows = list(rd)
    set_artist_lexicon(r.get('歌手', '') for r in rows)
    if '顶层目录' not in fields:
        fields.insert(fields.index('歌手') if '歌手' in fields else len(fields), '顶层目录')
    text_changed = 0
    watermark_fixed = 0
    samples = []
    for r in rows:
        # 平台水印污染（歌手/专辑/歌名被写成 kuwo 等）：从源文件路径重建
        if is_watermark_pollution(r.get('歌手'), r.get('专辑'), r.get('歌名')):
            before = {k: r.get(k, '') for k in ('歌手', '专辑', '歌名')}
            a, al, t = rebuild_from_source(r['源文件'])
            r['歌手'], r['专辑'], r['歌名'] = a, al, t
            r['信息来源'] = r.get('信息来源', '') + '+水印重建'
            text_changed += 1
            watermark_fixed += 1
            if len(samples) < 12:
                samples.append((before, {'歌手': a, '专辑': al, '歌名': t}))
        fixed = {k: clean_text_field(k, r.get(k, '')) for k in ('歌手', '专辑', '歌名')}
        diff = {k: v for k, v in fixed.items() if v != r.get(k, '')}
        if diff:
            text_changed += 1
            if len(samples) < 12:
                samples.append(({k: r.get(k, '') for k in diff}, diff))
            r.update(diff)
            r['信息来源'] = r.get('信息来源', '') + '+文本清洗'

    # 所有行按 顶层目录/歌手/专辑/歌名 重算目标路径（未知歌手不加前缀），顺序去重
    old_targets = [r['目标文件'] for r in rows]
    used = set()
    for r in rows:
        ext = os.path.splitext(r['源文件'])[1].lower()
        artist = clean(r['歌手'], '未知歌手')
        album = clean(r['专辑'], '未知专辑', 70)
        title = clean(r['歌名'], '未知歌名')
        forced = str(r.get('顶层目录', '')).strip() == DJ_FOLDER
        r['顶层目录'] = DJ_FOLDER if (forced or is_dj_source(r['源文件'])) else ''
        base = target_base(out_root, artist, album, title, r['源文件'],
                           DJ_FOLDER if forced else '')
        dst = base + ext
        n = 2
        while os.path.normcase(dst) in used:
            dst = '%s (%d)%s' % (base, n, ext)
            n += 1
        r['目标文件'] = dst
        used.add(os.path.normcase(dst))
    target_changed = sum(1 for i, r in enumerate(rows) if r['目标文件'] != old_targets[i])

    dest = output_path or path
    backup = ''
    if dest == path:
        backup = path + '.bak'
        shutil.copy2(path, backup)
    with open(dest, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)
    return text_changed, target_changed, len(rows), backup or dest, samples


def apply_plan(rows, mode):
    ok = skipped = failed = 0
    errors = []
    for i, r in enumerate(rows, 1):
        if r['状态'] == '已存在(大小相同,跳过)':
            skipped += 1
            continue
        src, dst = r['源文件'], r['目标文件']
        try:
            size_src = os.path.getsize(src)
            base, ext = os.path.splitext(dst)
            n = 2
            while os.path.exists(dst):
                if os.path.getsize(dst) == size_src:
                    skipped += 1
                    break
                dst = '%s (%d)%s' % (base, n, ext)
                n += 1
            else:
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                if mode == 'move':
                    shutil.move(src, dst)
                else:
                    shutil.copy2(src, dst)
                ok += 1
        except Exception as exc:
            failed += 1
            if len(errors) < 30:
                errors.append('%s -> %s : %s' % (src, dst, exc))
        if i % 500 == 0:
            print('  进度 %d/%d ...' % (i, len(rows)), flush=True)
    return ok, skipped, failed, errors


def main():
    default_root = os.path.splitdrive(os.path.abspath(__file__))[0] + os.sep
    ap = argparse.ArgumentParser(description='按 歌手/专辑/歌手-歌名.扩展名 整理歌曲')
    ap.add_argument('--root', default=default_root, help='扫描根目录（默认脚本所在盘根目录）')
    ap.add_argument('--out', default=None, help='输出根目录（默认 <盘符>:\\音乐整理结果）')
    ap.add_argument('--report-dir', default=None, help='报告目录（默认 <盘符>:\\整理报告）')
    ap.add_argument('--album-source', default='auto',
                    choices=['auto', 'tag', 'dir', 'collection', 'unknown'],
                    help='专辑层取值：auto=标签>专辑目录>来源合集；tag=标签否则未知专辑；'
                         'dir=父目录名；collection=来源合集名；unknown=未知专辑')
    ap.add_argument('--apply', action='store_true', help='真正执行（默认只预览）')
    ap.add_argument('--move', action='store_true', help='配合 --apply 使用：移动而非复制')
    ap.add_argument('--limit', type=int, default=0, help='只处理前 N 个文件（0=全部）')
    ap.add_argument('--exclude-dir', action='append', default=[], help='额外排除的目录（可多次）')
    ap.add_argument('--from-csv', default=None,
                    help='跳过扫描，直接按（可已人工校正的）整理计划.csv 执行，配合 --apply 使用')
    ap.add_argument('--fix-csv', default=None,
                    help='重算已有整理计划.csv（修复乱码、去推广标记与歌手编号、DJ 归类），不扫描、不整理')
    ap.add_argument('--out-csv', default=None,
                    help='配合 --fix-csv：另存为新 CSV（默认原位写回并备份 .bak）')
    args = ap.parse_args()

    root = os.path.abspath(args.root)
    drive = os.path.splitdrive(root)[0] + os.sep
    out_root = os.path.abspath(args.out or os.path.join(drive, '音乐整理结果'))
    report_dir = os.path.abspath(args.report_dir or os.path.join(drive, '整理报告'))
    if args.fix_csv:
        if not os.path.isfile(args.fix_csv):
            print('计划文件不存在:', args.fix_csv)
            return 1
        print('修复计划乱码 :', args.fix_csv)
        print('输出根目录   :', out_root)
        print('写出到       :', args.out_csv or '(原位写回，自动备份 .bak)')
        n, nt, total, dest, samples = fix_plan_csv(args.fix_csv, out_root, args.out_csv)
        print('共 %d 行，文本清洗 %d 行，目标路径更新 %d 行；结果/备份：%s' % (total, n, nt, dest))
        print('-- 修复示例 --')
        for before, after in samples:
            print('  %s  ->  %s' % (' | '.join(before.values()), ' | '.join(after.values())))
        return 0
    if not os.path.isdir(root):
        print('扫描根目录不存在:', root)
        return 1

    excludes = {os.path.normcase(out_root), os.path.normcase(report_dir)}
    excludes |= {os.path.normcase(os.path.abspath(p)) for p in args.exclude_dir}

    print('扫描根目录 :', root)
    print('输出根目录 :', out_root)
    print('专辑取值   :', args.album_source)
    print('模式       :', ('移动' if args.move else '复制') if args.apply else '仅预览(不改动文件)')
    if MutagenFile:
        print('标签增强   : mutagen 已启用')

    if args.from_csv:
        # 人工核对后的计划：不再扫描，按 CSV 中的 歌手/专辑/歌名 重建目标
        if not os.path.isfile(args.from_csv):
            print('计划文件不存在:', args.from_csv)
            return 1
        rows = load_plan_csv(args.from_csv, out_root)
        print('已载入计划 %d 条：%s' % (len(rows), args.from_csv))
        csv_path, txt_path, src_stat = args.from_csv, '', Counter(r['信息来源'] for r in rows)
    else:
        print('正在扫描音频文件 ...', flush=True)
        files = scan_files(root, excludes)
        print('找到音频文件 %d 个' % len(files), flush=True)
        if args.limit:
            files = files[:args.limit]
            print('按 --limit 只处理前 %d 个' % len(files), flush=True)
        if not files:
            print('没有找到音频文件。')
            return 0

        print('正在读取标签、分析命名规律 ...', flush=True)
        cache = collect_tags(files)
        pairs = []
        for p in files:
            parts = split_name(strip_track_no(Path(p).stem))
            if len(parts) == 2:
                pairs.append((p, parts[0], parts[1]))
        vocab = build_vocab(pairs)
        junk = detect_junk_artists(cache)
        if junk:
            print('已识别并剔除 %d 个非歌手标签（如 %s）' %
                  (len(junk), ', '.join(list(junk)[:3])), flush=True)
        ctx = {
            'cache': cache,
            'pairs': {p: (a, b) for p, a, b in pairs},
            'vocab': vocab,
            'junk': junk,
            'lex': build_artist_lexicon(cache, pairs, vocab, junk),
            'artist_weights': build_artist_weights(cache, pairs, junk),
            'album_votes': build_album_votes(cache, junk),
            'dir_order': build_dir_order(pairs),
        }
        set_artist_lexicon(ctx['lex'])
        rows = make_plan(files, root, out_root, args.album_source, ctx)
        csv_path, txt_path, src_stat = write_report(rows, report_dir, args.apply,
                                                    'move' if args.move else 'copy', out_root)
    print('\n-- 信息来源分布 --')
    for k, v in src_stat.most_common():
        print('  %-22s %d' % (k, v))
    print('\n-- 整理结果示例（前 12 条）--')
    for r in rows[:12]:
        print('  %s\n    -> %s' % (r['源文件'], os.path.relpath(r['目标文件'], out_root)))
    print('\n计划: %s' % csv_path)
    if txt_path:
        print('报告: %s' % txt_path)

    if args.apply:
        print('\n开始执行（%s）...' % ('移动' if args.move else '复制'), flush=True)
        ok, skipped, failed, errors = apply_plan(rows, 'move' if args.move else 'copy')
        print('完成：成功 %d，跳过 %d，失败 %d' % (ok, skipped, failed))
        if errors:
            print('失败样例：')
            for e in errors:
                print(' ', e)
    else:
        print('\n这是预览，未改动任何文件。')
        print('  核对 整理计划.csv 后可直接在 Excel 中修正 歌手/专辑/歌名 三列，然后：')
        print('    python music_organizer.py --from-csv "%s" --apply' % csv_path)
        print('  若不想保留原文件，再加 --move（只移动，不删除）。')
    return 0


if __name__ == '__main__':
    sys.exit(main())

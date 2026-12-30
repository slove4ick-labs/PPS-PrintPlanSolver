"""v3.9.0: підмножини Noto Sans CJK для PDF (templates/fonts/NotoSans<JP|KR>-Subset[-Bold].ttf).

    python tools/make_cjk_font.py ja ko --src /usr/share/fonts/truetype/noto/NotoSansCJK-VF.ttf.ttc

Джерело — варіативний TrueType Noto Sans CJK (OFL). Створюються статичні накреслення 400 і 700, далі підмножина:
ASCII/Latin-1, розділові знаки, кана + JIS X 0208, кандзі рівня 1 (ja) або KS X 1001 (ko) + усі символи з locales/<код>.json.
Після додавання нових текстів у мовний пакет — запустити знову (тест i18n_check перевіряє покриття гліфів)."""
import argparse
import json
import sys
from pathlib import Path

from fontTools import subset
from fontTools.ttLib import TTCollection
from fontTools.varLib import instancer

ROOT = Path(__file__).resolve().parents[1]
FONTS = ROOT / 'templates' / 'fonts'
SPEC = {'ja': (0, 'NotoSansJP-Subset', 'euc-jp', None), 'ko': (1, 'NotoSansKR-Subset', 'euc-kr', None)}


def codec_chars(codec):
    chars = set()
    if codec == 'euc-jp':          # JIS X 0208: символи й кана (ряди 1–8) + кандзі рівня 1 (ряди 16–47)
        for lead in list(range(0xA1, 0xA9)) + list(range(0xB0, 0xD0)):
            for trail in range(0xA1, 0xFF):
                try:
                    chars.add(bytes([lead, trail]).decode('euc-jp'))
                except UnicodeDecodeError:
                    pass
    elif codec == 'euc-kr':
        for lead in range(0xA1, 0xFE):
            for trail in range(0xA1, 0xFF):
                try:
                    chars.add(bytes([lead, trail]).decode('euc-kr'))
                except UnicodeDecodeError:
                    pass
        chars = {c for c in chars if not (0x4E00 <= ord(c) <= 0x9FFF or 0xF900 <= ord(c) <= 0xFAFF)}   # без ханча
    return chars


def catalog_chars(code):
    chars = set()
    def walk(v):
        if isinstance(v, str):
            chars.update(v)
        elif isinstance(v, list):
            for x in v:
                walk(x)
        elif isinstance(v, dict):
            for x in v.values():
                walk(x)
    path = ROOT / 'locales' / f'{code}.json'
    if path.is_file():
        walk(json.loads(path.read_text(encoding='utf-8')))
    return chars


def build(code, src):
    index, stem, codec, _ = SPEC[code]
    base = set(chr(c) for c in range(0x20, 0x17F)) | set(chr(c) for c in range(0x2010, 0x2060)) \
        | set('←↑→↓×÷±≤≥≠≈№○●■□▲▼★☆・「」『』【】〈〉《》〜～￥％＆（）＋，－．：；＜＝＞？！') | codec_chars(codec) | catalog_chars(code)
    options = subset.Options()
    options.layout_features = ['kern', 'locl', 'vert', 'vrt2']
    options.notdef_outline = True
    options.glyph_names = False
    options.hinting = False
    options.name_IDs = [1, 2, 3, 4, 6]
    font = TTCollection(src).fonts[index]
    sub = subset.Subsetter(options)
    sub.populate(unicodes=sorted({ord(c) for c in base if len(c) == 1}))
    sub.subset(font)                                   # спершу підмножина (варіативна) — потім статичні накреслення
    for weight, suffix in ((400, ''), (700, '-Bold')):
        static = instancer.instantiateVariableFont(font, {'wght': weight}, inplace=False)
        for tag in ('fvar', 'avar', 'STAT', 'gvar', 'HVAR', 'MVAR'):
            if tag in static:
                del static[tag]
        out = FONTS / f'{stem}{suffix}.ttf'
        static.save(out)
        print(out.name, out.stat().st_size // 1024, 'KB', len(static.getBestCmap()), 'символів', flush=True)


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('codes', nargs='+', choices=sorted(SPEC))
    ap.add_argument('--src', default='/usr/share/fonts/truetype/noto/NotoSansCJK-VF.ttf.ttc')
    a = ap.parse_args()
    for c in a.codes:
        build(c, a.src)

"""v3.9.0: locales/zh-Hant.json = автоматична конверсія locales/zh.json (спрощена → традиційна, варіант zh-tw).
Потребує пакета zhconv (лише для збирання). Ключі (українські тексти) і плейсхолдери не змінюються."""
import json
import sys
from pathlib import Path

import zhconv

ROOT = Path(__file__).resolve().parents[1]


def conv(value):
    if isinstance(value, str):
        return zhconv.convert(value, 'zh-tw')
    if isinstance(value, list):
        return [conv(v) for v in value]
    if isinstance(value, dict):
        return {k: conv(v) for k, v in value.items()}
    return value


def main():
    zh = json.loads((ROOT / 'locales' / 'zh.json').read_text(encoding='utf-8'))
    out = {}
    for key, value in zh.items():
        # ключі словників — українські/англійські тексти-джерела — лишаються без змін
        if key in ('locale', 'name', 'catalog_role', 'pdf_fonts'):
            out[key] = value
        elif key.endswith('_patterns'):
            out[key] = [[src, conv(dst)] for src, dst in value]
        elif isinstance(value, dict):
            out[key] = {k: conv(v) for k, v in value.items()}
        else:
            out[key] = conv(value)
    out['locale'] = 'zh-Hant'
    out['name'] = '繁體中文'
    (ROOT / 'locales' / 'zh-Hant.json').write_text(json.dumps(out, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    zh['name'] = '简体中文'
    (ROOT / 'locales' / 'zh.json').write_text(json.dumps(zh, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print('zh-Hant.json збережено')


if __name__ == '__main__':
    sys.exit(main())

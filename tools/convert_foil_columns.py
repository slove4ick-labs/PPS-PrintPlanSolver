"""v3.7.0: перетворення вхідних файлів зі старою колонкою Foil у новий формат (Колір фольги + Елементи тиснення фольгою).

Запуск (з папки програми, явним Python з venv):
    "<venv>\\Scripts\\python.exe" tools\\convert_foil_columns.py <файл.xlsx> [<файл2.xlsx> ...] [--out <папка>]
Вхідні файли не змінюються; поруч (або в --out) створюється <ім’я>_foil370.xlsx. Код виходу 0 — усе перетворено
без рядків «переглянути», 2 — є рядки для ручного перегляду, 1 — помилка.
"""
from pathlib import Path
import argparse
import json
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from engine import processor as E          # noqa: E402
from engine.foil_convert import convert_file  # noqa: E402


def main(argv=None):
    ap = argparse.ArgumentParser(description='Старий формат фольги (Foil) → Колір фольги + Елементи тиснення фольгою')
    ap.add_argument('files', nargs='+')
    ap.add_argument('--out', default=None, help='папка результату (стандартно — поруч із вхідним файлом)')
    a = ap.parse_args(argv)
    s = E.default_settings()
    sp = ROOT / 'settings.json'
    if sp.exists():
        s.update(json.loads(sp.read_text(encoding='utf-8')))
    code = 0
    for f in a.files:
        try:
            r = convert_file(f, a.out, s)
        except Exception as e:
            print(f'ПОМИЛКА {f}: {e}')
            code = 1
            continue
        print(f'OK {f} -> {r["xlsx"]}: рядків з фольгою {r["converted"]}')
        for rn, old, col, el, why in r['review']:
            print(f'  ПЕРЕГЛЯНУТИ рядок {rn}: «{old}» -> колір «{col}», елемент «{el or ""}» ({why})')
        if r['review'] and code == 0:
            code = 2
    return code


if __name__ == '__main__':
    sys.exit(main())

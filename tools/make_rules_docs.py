"""Перегенерує docs/Опис_умов_обробки.md і .xlsx з engine (SSOT: engine/rule_catalog.py + стандартні параметри settings.json).
Запуск: python tools/make_rules_docs.py. Файли в docs/ перезаписуються (це довідкові документи пакета, а не результат розрахунку)."""
import sys, json
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from engine import processor as E  # noqa: E402
from engine.rule_catalog import PARAM_LABELS  # noqa: E402
from openpyxl import Workbook  # noqa: E402


def main():
    s = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))
    p = E.resolve_parameters({}, s)
    items = E.rules(p, s)
    docs = ROOT / 'docs'
    docs.mkdir(exist_ok=True)
    (docs / 'Опис_умов_обробки.md').write_text(f'# Опис умов обробки — Print Plan Solver {E.VERSION}\n\n' + E.rule_text(items) + '\n',
                                               encoding='utf-8')
    wb = Workbook()
    wb.remove(wb.active)
    rows = [[r['rule_name'], ', '.join(r['source_columns']), r['plain_language'],
             '; '.join(f"{PARAM_LABELS.get(k, k)} = {E.show_value(k, v)}" for k, v in r['active_parameters'].items())]
            for r in items]
    ws = E.add_sheet(wb, 'Правила', ['Правило', 'Колонки', 'Опис простою мовою', 'Параметри'], rows)
    ws.column_dimensions['A'].width, ws.column_dimensions['B'].width = 40, 28
    ws.column_dimensions['C'].width, ws.column_dimensions['D'].width = 100, 40
    wb.save(docs / 'Опис_умов_обробки.xlsx')
    print(f'[OK] docs/Опис_умов_обробки.md / .xlsx — {len(items)} правил, версія {E.VERSION}')


if __name__ == '__main__':
    main()

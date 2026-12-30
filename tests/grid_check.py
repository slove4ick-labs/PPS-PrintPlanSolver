"""Схема, легенда, PDF і правила для будь-якої сітки (кількість потоків × деталей у потоці). Викликається з run_tests.py."""
from pathlib import Path
import sys, json, re, tempfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from engine import processor as E                     # OR-Tools first (inside processor)
from openpyxl import load_workbook

GRIDS = [(7, 3), (8, 3), (9, 3), (12, 4), (5, 2), (3, 3), (10, 1)]


def check(L, S, out):
    s = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))
    s['parameters'] = dict(E.DEFAULTS, LongSide=L, ShortSide=S, MinSheetsPerType=0, TolPartsMax=300)
    s.update(scenarios=False, export_pdf=True,
             solver=dict(s.get('solver', {}), calc_mode='Ручний', lns_time_sec=0, group_time_limit_sec=5, advisor_time_limit_sec=3, price_table=False))
    res = E.run_processing(str(ROOT / 'input' / 'PrintParts_DEMO.xlsx'), str(ROOT / 'templates' / 'makeready_norms.xlsx'),
                           str(out / f'g{L}x{S}'), s)
    wb = load_workbook(res)
    V = {r[0]: r[1] for r in wb['Перевірка'].iter_rows(min_row=2, values_only=True)}
    ws = wb['Схеми']
    bad = []
    leg_col = None
    for row in ws.iter_rows(min_row=4):
        vals = [c.value for c in row]
        if len(vals) > 1 and isinstance(vals[1], str) and vals[1].startswith('#'):
            n = 0
            while 1 + n < len(vals) and isinstance(vals[1 + n], str) and vals[1 + n].startswith('#'):
                n += 1
            if n not in (L, S):
                bad.append(f'рядок {row[0].row}: {n} клітинок')
            if 1 + n < len(vals) and vals[1 + n] not in (None, ''):
                bad.append(f'рядок {row[0].row}: немає розділювача між схемою і легендою')
        if '№' in vals:
            leg_col = vals.index('№') + 1
    pdf = Path(res).with_suffix('.schemes.pdf').read_bytes()
    pages = len(re.findall(rb'/Type\s*/Page(?![s\w])', pdf))
    rules = ' '.join(r[2] for r in wb['Правила'].iter_rows(min_row=2, values_only=True))
    sc = {r[0]: r[2] for r in wb['Самоперевірка'].iter_rows(min_row=2, values_only=True)}
    display = all(sc[k] == 'OK' for k in ('V18', 'V19', 'V20', 'V21', 'V22', 'V24', 'V34'))
    pr = [r for r in wb['Проблеми'].iter_rows(min_row=2, values_only=True) if r[1] and 'неможливо' in str(r[2])]
    reason_ok = all('вставок машини' in str(r[3]) for r in pr) if L > 8 else True
    ok = (display and not bad and pages == V['Кількість типів аркушів'] and f'= {L} × {S} =' in rules
          and ('7 × 3 = 21' not in rules or (L, S) == (7, 3)) and leg_col is not None and leg_col > 2 + max(L, S)
          and reason_ok)
    return ok, dict(grid=f'{L}×{S}', types=V['Кількість типів аркушів'], selfcheck=V['Самоперевірка'], pdf_pages=pages,
                    legend_col=leg_col, unplaced=len(pr), issues=bad[:3])


if __name__ == '__main__':
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(tempfile.mkdtemp())
    res = []
    for L, S in GRIDS:
        try:
            ok, d = check(L, S, out)
        except Exception as e:
            ok, d = False, f'{type(e).__name__}: {e}'
        res.append(['Будь-яка сітка', f'Сітка {L}×{S}: схема, легенда, PDF, правила, самоперевірка', ok, str(d)[:160]])
        print(res[-1], flush=True)
    print('RESULT ' + json.dumps(res, ensure_ascii=False))

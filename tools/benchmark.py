"""Регресійна перевірка на еталонних замовленнях (v3.1.0, порада 15).
Кожне замовлення tests/benchmarks/*.xlsx рахується зі стандартними параметрами settings.json у ДЕТЕРМІНОВАНОМУ режимі
(однаковий результат на будь-якому ПК), без кешу, варіантів і PDF. Результат порівнюється з tests/benchmarks/baseline.json:
  ПОМИЛКА — гірше за ієрархією: більше порушень; або стільки ж порушень і більше типів; або ті самі порушення і типи,
            а чистих аркушів більше ніж на 1 %; або самоперевірка не OK (v3.3.2);
  КРАЩЕ  — менше порушень / типів / аркушів у тому ж порядку (оновіть еталон ключем --update).
Запуск: 07_run_benchmarks.bat  або  python tools/benchmark.py [--update] [--only B1,B4]
Звіт: tests/benchmarks/last_benchmark_report.txt. Код виходу 0 = не гірше за еталон."""
import sys, json, time, tempfile, shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
BENCH = ROOT / 'tests' / 'benchmarks'
BASE = BENCH / 'baseline.json'
SHEETS_TOL = 0.01


def settings():
    s = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))
    s.update(scenarios=False, export_pdf=False)
    s['solver'] = dict(s['solver'], calc_mode='Ручний', lns_time_sec=10, deterministic='Так', use_cache='Ні', workers=8,
                       group_time_limit_sec=10,
                       advisor_time_limit_sec=3, price_time_limit_sec=3, alt_count=0, blockers_enabled='Ні',
                       scenario_processes=1)
    return s


def verdict(r, b):
    """v3.3.2: порівняння з еталоном за канонічною ієрархією (порушення → типи → чисті аркуші), а не «будь-що гірше»:
    менше порушень або типів ціною кількох аркушів — КРАЩЕ, а не ПОМИЛКА. Аркуші — з допуском SHEETS_TOL."""
    head_r, head_b = (r['viol'], r['types']), (b['viol'], b['types'])
    worse = (head_r > head_b or (head_r == head_b and r['good'] > b['good'] * (1 + SHEETS_TOL))
             or not str(r.get('selfcheck', 'OK')).startswith('OK'))
    if worse:
        return 'ПОМИЛКА'
    return 'КРАЩЕ' if (r['viol'], r['types'], r['good']) < (b['viol'], b['types'], b['good']) else 'OK'


def run_one(path, out):
    from engine.processor import run_processing
    from openpyxl import load_workbook
    t0 = time.time()
    r = run_processing(str(path), str(ROOT / 'templates' / 'makeready_norms.xlsx'), str(out), settings())
    wb = load_workbook(r, read_only=True)
    v = {a[0]: a[1] for a in wb['Перевірка'].iter_rows(min_row=2, values_only=True)}
    wb.close()
    return dict(types=v['Кількість типів аркушів'], good=v['Чистих аркушів'], viol=v['Кількість порушень'],
                selfcheck=str(v['Самоперевірка']), lb=v['Нижня межа кількості типів (гарантована)'],
                sec=round(time.time() - t0, 1))


def main():
    update = '--update' in sys.argv
    only = None
    if '--only' in sys.argv:
        only = set(sys.argv[sys.argv.index('--only') + 1].split(','))
    global BASE
    if '--baseline' in sys.argv:                # v3.3.6: окремий еталон іншого середовища (baseline_linux.json)
        BASE = Path(sys.argv[sys.argv.index('--baseline') + 1]).resolve()
    base = json.loads(BASE.read_text(encoding='utf-8')) if BASE.exists() else {}
    tmp = Path(tempfile.mkdtemp(prefix='pps_bench_'))
    lines, bad, new = [], 0, dict(base)
    try:
        for f in sorted(BENCH.glob('B*.xlsx')):
            key = f.stem
            if only and key.split('_')[0] not in only:
                continue
            try:
                r = run_one(f, tmp / key)
            except Exception as e:
                lines.append(f'ПОМИЛКА | {key} | {type(e).__name__}: {e}')
                bad += 1
                continue
            b = base.get(key)
            state = 'НОВИЙ'
            if b:
                state = verdict(r, b)
                bad += state == 'ПОМИЛКА'
            elif not r['selfcheck'].startswith('OK'):
                state, bad = 'ПОМИЛКА', bad + 1
            lines.append(f"{state} | {key} | типів {r['types']} (еталон {b['types'] if b else '—'}, межа {r['lb']}) | "
                         f"чистих {r['good']} (еталон {b['good'] if b else '—'}) | порушень {r['viol']} "
                         f"(еталон {b['viol'] if b else '—'}) | самоперевірка {r['selfcheck']} | {r['sec']} с")
            print(lines[-1], flush=True)
            if update or not b:
                new[key] = {k: r[k] for k in ('types', 'good', 'viol')}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    if update or any(k not in base for k in new):
        BASE.write_text(json.dumps(new, ensure_ascii=False, indent=2), encoding='utf-8')
    from engine.processor import VERSION
    head = [f'Print Plan Solver {VERSION} — еталонні замовлення', f'Гірше за еталон: {bad}', '']
    (BENCH / ('last_benchmark_report.txt' if BASE.name == 'baseline.json' else f'last_benchmark_report_{BASE.stem}.txt')).write_text('\n'.join(head + lines), encoding='utf-8')
    print(head[1])
    return 1 if bad else 0


if __name__ == '__main__':
    raise SystemExit(main())

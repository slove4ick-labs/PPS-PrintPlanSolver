"""Process / cancellation checks (called from run_tests.py). Must be guarded by __main__: Windows uses 'spawn'."""
from pathlib import Path
import sys, json, time

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
CASES = []
DEADLINE = 300          # v3.3.6: жодна перевірка не чекає безкінечно (раніше — лише загальний таймаут 900 с)


def check_of(result):
    from openpyxl import load_workbook
    return {r[0]: r[1] for r in load_workbook(result)['Перевірка'].iter_rows(min_row=2, values_only=True)}


def cancel_test():
    import time
    from src.run_process import Run
    out = T / 'cancel'
    out.mkdir(exist_ok=True)
    (out / 'PrintPlan_old.xlsx').write_text('keep')
    r = Run(str(INP), str(NF), str(out), dict(S, scenarios=True, export_pdf=True))
    t0, seen = time.time(), []
    # v3.8.1: чекаємо етап точної моделі до DEADLINE (було 60 с): на завантаженому ПК (OneDrive, паралельні процеси)
    # евристика могла не встигнути за 60 с → тест падав, хоча скасування працює
    while time.time() - t0 < DEADLINE and not any('Точна модель' in str(m) for m in seen):
        ms = r.poll(0.2)
        seen += ms
        if any(m[0] in ('ok', 'fail') for m in ms):
            break
    t1 = time.time()
    r.cancel()
    took = time.time() - t1
    left = sorted(p.name for p in out.iterdir())
    return (not r.alive() and took < 10 and left == ['PrintPlan_old.xlsx']
            and any('Точна модель' in str(m) for m in seen)), (round(took, 2), left,
                                                               str(seen[-1])[:60] if seen else 'немає повідомлень')
CASES.append(( 'Скасування під час точної моделі: процес зупинено < 10 с, старі файли не зачеплено', cancel_test))
def cancel_partial():
    from src.run_process import Run
    out = T / 'cancel2'
    r = Run(str(INP), str(NF), str(out), dict(S1, export_pdf=True))
    t0 = time.time()
    while True:
        if time.time() - t0 > DEADLINE:
            r.cancel()
            return False, f'самоперевірку не досягнуто за {DEADLINE} с'
        ms = r.poll(0.05)
        if any('Самоперевірка' in str(m) for m in ms):
            break
        if any(m[0] != 'progress' for m in ms):
            return False, ('завершився раніше', ms)
    had = sorted(p.name for p in out.iterdir())
    removed = r.cancel()
    left = sorted(p.name for p in out.iterdir())
    return bool(had) and not left and sorted(removed) == had, (had, left)
CASES.append(( 'Скасування після запису Excel/PDF: незавершені файли видалено', cancel_partial))
def process_ok():
    from src.run_process import Run
    r = Run(str(INP), str(NF), str(T / 'proc'), S1)
    end, n, t0 = None, 0, time.time()
    while end is None:
        if time.time() - t0 > DEADLINE:
            r.cancel()
            return False, f'розрахунок не завершено за {DEADLINE} с'
        for m in r.poll(0.5):
            if m[0] == 'progress':
                n += 1
            else:
                end = m
    return end[0] == 'ok' and n > 3 and check_of(end[1])['Самоперевірка'].startswith('OK'), (end[0], n)
CASES.append(( 'Розрахунок в окремому процесі: прогрес і результат передаються, самоперевірка OK', process_ok))
def process_fail():
    from src.run_process import Run
    r = Run(str(T / 'nope.xlsx'), str(NF), str(T / 'procf'), S1)
    end, t0 = None, time.time()
    while end is None:
        if time.time() - t0 > DEADLINE:
            r.cancel()
            return False, f'помилку не отримано за {DEADLINE} с'
        end = next((m for m in r.poll(0.5) if m[0] != 'progress'), None)
    return end[0] == 'fail' and 'не знайдено' in end[1], end[:2]
CASES.append(( 'Помилка в процесі розрахунку → зрозуміле повідомлення в програму', process_fail))


if __name__ == '__main__':
    T = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / 'output' / '_cancel_check'
    T.mkdir(parents=True, exist_ok=True)
    INP = ROOT / 'input' / 'PrintParts_DEMO.xlsx'
    NF = ROOT / 'templates' / 'makeready_norms.xlsx'
    S = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))
    S.pop('parameter_source', None)
    # v3.3.6: як у run_tests.st(): без кешу, альтернатив і «Що заважає» — перевіряється процес і скасування, а не якість
    # плану; «Що заважає» (до 40 точних розрахунків) робило тест повільним і нестабільним за часом
    S['solver'] = dict(S['solver'], calc_mode='Ручний', lns_time_sec=0, use_cache='Ні', alt_count=0,
                       blockers_enabled='Ні')
    S1 = dict(S, scenarios=False, export_pdf=False,
              solver=dict(S['solver'], group_time_limit_sec=10, advisor_time_limit_sec=5, price_table=False))
    out = []
    prog = T / 'progress.txt'                  # v3.3.6: хід перевірок — для звіту, якщо підпроцес не завершиться

    def mark(line):
        print(line, flush=True)
        with prog.open('a', encoding='utf-8') as f:
            f.write(line + '\n')
    for name, fn in CASES:
        mark('START ' + name)
        t1 = time.time()
        try:
            ok, det = fn()
        except Exception as e:
            ok, det = False, f'{type(e).__name__}: {e}'
        out.append(['Скасування', name, bool(ok), f'{str(det)[:140]} · {time.time() - t1:.0f} с'])
        mark('CASE ' + json.dumps(out[-1], ensure_ascii=False))
    print('RESULT ' + json.dumps(out, ensure_ascii=False))

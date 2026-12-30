"""Паралельний розрахунок «Варіантів» і скасування разом з процесами-воркерами (v3.0.5).
Викликається з run_tests.py. Окремий скрипт під __main__: Windows і тести використовують 'spawn'."""
from pathlib import Path
import sys, json, os, time, subprocess

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
CASES = []


def alive(pid):
    if os.name == 'nt':
        out = subprocess.run(['tasklist', '/FI', f'PID eq {pid}'], capture_output=True, text=True,
                             creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0)).stdout
        return str(pid) in out
    try:
        os.kill(pid, 0)
    except OSError:
        return False
    try:                                            # zombie = finished, only not reaped yet
        return Path(f'/proc/{pid}/stat').read_text().split()[2] != 'Z'
    except OSError:
        return True


def same_rows():
    from engine.processor import run_processing
    from openpyxl import load_workbook
    res = {}
    for n in (1, 2):
        s = dict(S, solver=dict(S['solver'], scenario_processes=n))
        t0 = time.time()
        r = run_processing(str(REAL), str(NF), str(T / f'p{n}'), s)
        w = load_workbook(r)
        rows = list(w['Варіанти розрахунку'].iter_rows(min_row=2, values_only=True))
        sc = {x[0]: x[2] for x in w['Самоперевірка'].iter_rows(min_row=2, values_only=True)}
        names = [x[1] for x in rows if not str(x[1]).startswith('Пара:')]      # пари залежать від найкращих перемикачів
        res[n] = ((names, len(rows)), all(v == 'OK' for v in sc.values()), round(time.time() - t0))
    return (res[1][0] == res[2][0] and res[1][1] and res[2][1]), \
        dict(rows=res[1][0][1], sec_1=res[1][2], sec_2=res[2][2], cpu=os.cpu_count())
CASES.append(('Варіанти у 2 процесах = послідовно (ті самі рядки), самоперевірка OK', same_rows))


def cancel_workers():
    from src.run_process import Run
    pid_dir = T / 'pids'
    pid_dir.mkdir(parents=True, exist_ok=True)
    os.environ['PPS_PID_DIR'] = str(pid_dir)
    try:
        s = dict(S, solver=dict(S['solver'], scenario_processes=2, scenario_time_limit_sec=20))
        r = Run(str(REAL), str(NF), str(T / 'pc'), s)
        t0 = time.time()
        while time.time() - t0 < 300 and len(list(pid_dir.glob('*.pid'))) < 2:
            ms = r.poll(0.2)
            end = [m for m in ms if m[0] != 'progress']
            if end:
                return False, ('розрахунок завершився до запуску воркерів', end[0][:2])
        pids = [int(p.stem) for p in pid_dir.glob('*.pid')]
        r.cancel()
        time.sleep(1.5)
        left = [p for p in pids if alive(p)]
        return bool(pids) and not left and not r.alive(), dict(workers=pids, left=left)
    finally:
        os.environ.pop('PPS_PID_DIR', None)
CASES.append(('Скасування під час паралельних варіантів зупиняє і процеси-воркери', cancel_workers))


if __name__ == '__main__':
    T = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / 'output' / '_parallel_check'
    T.mkdir(parents=True, exist_ok=True)
    REAL = ROOT / 'tests' / 'fixtures' / 'PrintParts_20261014_144207.xlsx'
    NF = ROOT / 'templates' / 'makeready_norms.xlsx'
    S = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))
    S.update(export_pdf=False)
    S['solver'] = dict(S['solver'], calc_mode='Ручний', lns_time_sec=0, group_time_limit_sec=6, scenario_time_limit_sec=3, scenario_phase_b_sec=1,
                       advisor_time_limit_sec=3, price_time_limit_sec=3, pair_scenarios=2)
    out = []
    for name, fn in CASES:
        try:
            ok, det = fn()
        except Exception as e:
            ok, det = False, f'{type(e).__name__}: {e}'
        out.append(['Паралельно', name, bool(ok), str(det)[:160]])
        print(out[-1], flush=True)
    print('RESULT ' + json.dumps(out, ensure_ascii=False))

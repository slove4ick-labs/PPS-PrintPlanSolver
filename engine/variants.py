"""«Варіанти розрахунку» (v3.0.5): сценарії, пари перемикачів, пошук мінімального N / допуску, Парето,
«Що змінилось», «Мінімум доведено», графік «типи ↔ чисті аркуші», паралельний розрахунок.

Engine only (no GUI). Every scenario = compute_plan(quick=True) with changed parameters — the same SSOT rules.
Parallel mode: ProcessPoolExecutor with the 'spawn' context (same on Windows / EXE / tests). Worker function is a
top-level function of this module, so it is picklable; nothing is imported dynamically.
"""
import os
import json
import math
import multiprocessing as mp
from concurrent.futures import ProcessPoolExecutor, as_completed

from engine import timing as TM                     # v3.6.0: заміри часу (статистика процесів-воркерів)
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import ScatterChart, Reference, Series

HEAD = ['№', 'Сценарій', 'Змінено', 'Метод', 'Типів аркушів', 'Чистих аркушів',
        'Надтираж, шт', 'Недодрук, шт', 'Порушень допуску', 'Статус', 'Різниця від основного', 'Різниця чистих аркушів',
        'Мінімум доведено', 'Що змінилось', 'Висновок', 'Оцінка']
# v3.0.7: «Приладка», «Видати аркушів», «Очікувано типів» більше не формуються (були приховані колонки);
# «Очікувано типів» порадника — у .variants.json (expected) для самоперевірки V37
CHART_SHEET = 'Графік варіантів'
PARETO = 'найкращий (Парето)'
GREEN, GREY = 'C6EFCE', '808080'
NOT_RECALC = 'не перераховувався'
PROVEN_YES, PROVEN_NO = 'так', 'ні (може бути менше)'


# ---------------- evaluation (runs in this process or in a worker) ----------------

def _pid_mark():
    d = os.environ.get('PPS_PID_DIR')            # tests only: lets the cancellation test find worker processes
    if d:
        try:
            open(os.path.join(d, f'{os.getpid()}.pid'), 'w').close()
        except OSError:
            pass


def _eval_one(parts, p, settings, ov, warm):
    from engine import processor as E
    try:
        q = E.with_overrides(p, ov) if ov else p
        t, inf, pr = E.compute_plan(parts, q, settings, quick=True, warm=warm)
        s = E._summary(t, parts, q)
        s['viol'] += len(pr)
        return dict(ok=True, s=s, method=inf['method'], proven=bool(len(t) == inf['lower_bound'] and inf['proven_all']),
                    sets=[sorted(x['Counts']) for x in t], printed=dict(E.printed(t)))
    except Exception as e:                       # one failed scenario never breaks the others
        return dict(ok=False, err=str(e))


def _search(task):
    """Binary search of the smallest integer value of one parameter for which the goal is reached.
    goal 'noviol' — no violations; 'fewer' — no violations and fewer types than the main result.
    v3.6.0: task['known'] — результати тих самих розрахунків із «Сценаріїв» (не рахуються вдруге); «перевірено
    значень» — як і раніше, кількість різних значень, які перевірив пошук."""
    known = task.get('known') or {}
    cache, asked, hits = {}, set(), set()

    def ev(v):
        asked.add(v)
        if v not in cache:
            ek = effective_params(task['parts'], task['p'], {task['key']: v})     # v3.6.1: канонічний ключ
            if ek in known:
                hits.add(v)
            cache[v] = known[ek] if ek in known else _eval_one(task['parts'], task['p'], task['settings'],
                                                               {task['key']: v}, task['warm'])
        return cache[v]

    def ok(v):
        r = ev(v)
        if not r['ok'] or r['s']['viol']:
            return False
        return task['goal'] == 'noviol' or r['s']['types'] < task['base_types']

    lo, hi = task['lo'], task['hi']
    if lo > hi or not ok(hi):
        return dict(ok=True, found=None, res=cache.get(hi), evals=len(asked), reused=len(hits))
    while lo < hi:
        mid = (lo + hi) // 2
        if ok(mid):
            hi = mid
        else:
            lo = mid + 1
    return dict(ok=True, found=hi, res=ev(hi), evals=len(asked), reused=len(hits))


def _worker(task):
    _pid_mark()
    timer = TM.worker_start()                       # v3.6.0: лише в окремому процесі (spawn)
    if task.get('kind') == 'search':
        res = _search(task)
    else:
        res = _eval_one(task['parts'], task['p'], task['settings'], task.get('ov'), task.get('warm'))
    st = TM.worker_stats(timer)
    if st is not None:
        res['timing'] = st
    return res


def _json_default(v):
    if isinstance(v, (set, frozenset)):
        return sorted(map(str, v))
    return str(v)


SWITCH_CANON_MAX_PARTS = 120          # v3.6.1: більше деталей — перемикачі не канонізуються (матриця сумісності O(n²))
_CM_CACHE = {}


def _compat(parts, q):
    from engine import processor as E
    key = (id(parts), len(parts), tuple(q[k] for k in E.SWITCH_KEYS))
    if key not in _CM_CACHE:
        if len(_CM_CACHE) > 256:
            _CM_CACHE.clear()
        _CM_CACHE[key] = (parts, E.compat_matrix(parts, q))      # parts у кеші: id не дістанеться іншому списку
    hit = _CM_CACHE[key]
    return hit[1] if hit[0] is parts else E.compat_matrix(parts, q)


def effective_params(parts, p, ov):
    """v3.6.1: КАНОНІЧНІ ефективні параметри сценарію — значення, які не можуть змінити розрахунок, зводяться до
    одного представника (доведено за кодом engine, див. CHANGE_SUMMARY 3.6.1):
      • «Допуск для N деталей»: N ≥ кількості деталей ≡ N = кількості деталей (усі можуть мати допуск);
      • «Допуск униз» ≥ 100 % ≡ 100 % (нижня межа і так 1 шт);
      • перелік «Деталі на склад» без галочки «Деталі на склад» не діє; з галочкою — лише деталі цього файла;
      • перемикач міксу (MIX_KEYS, конгрев, Debossing), який не змінює жодної пари сумісності деталей, ≡ базовому
        значенню (перемикачі діють лише через сумісність деталей — так само «не впливає» для одиночних сценаріїв).
    Повертає JSON-рядок (ключ для пропуску однакових розрахунків)."""
    from engine import processor as E
    q = E.with_overrides(p, ov) if ov else p
    d = {k: q[k] for k in sorted(q) if not str(k).startswith('_')}
    names = {x['PartName'] for x in parts}
    d['TolPartsMax'] = min(int(d.get('TolPartsMax') or 0), len(parts))
    d['ToleranceMinusPct'] = min(float(d.get('ToleranceMinusPct') or 0), 100.0)
    d['StockParts'] = (sorted(set(d.get('StockParts') or ()) & names) if d.get('StockEnabled') == 'Так' else [])
    if ov and len(parts) <= SWITCH_CANON_MAX_PARTS:
        cur = q
        for k in E.SWITCH_KEYS:
            if cur[k] != p[k]:
                trial = E.with_overrides(cur, {k: p[k]})
                if _compat(parts, trial) == _compat(parts, cur):
                    cur, d[k] = trial, p[k]
    return json.dumps(d, default=_json_default, ensure_ascii=False, sort_keys=True)


def task_key(task):
    """v3.6.0: відбиток задачі «Варіантів»: ефективні параметри, налаштування розв’язувача, той самий набір деталей
    і той самий стартовий план. Однаковий відбиток = однаковий розрахунок: у відтворюваному режимі результат
    ідентичний, тому він рахується один раз. v3.6.1: параметри — канонічні (effective_params)."""
    solver = json.dumps(task['settings'].get('solver', {}), default=_json_default, sort_keys=True)
    extra = tuple(task.get(k) for k in ('kind', 'key', 'lo', 'hi', 'goal', 'base_types'))
    return (effective_params(task['parts'], task['p'], task.get('ov')), solver, id(task['parts']),
            id(task.get('warm')), extra)


def _run_unique(tasks, nproc, memo, progress=None, pct=(60, 88), label='Варіанти'):
    """_run_tasks без повторів: задачі з однаковим відбитком (task_key) рахуються один раз; memo — спільний для
    кількох пакетів (сценарії, потім пари і пошук). Повертає (результати, скільки задач узято з memo)."""
    det = all(str((t['settings'].get('solver') or {}).get('deterministic', 'Ні')) == 'Так' for t in tasks)
    if not det:                                     # без відтворюваного режиму повтор може дати інший результат
        return _run_tasks(tasks, nproc, progress, pct, label), 0
    keys = [task_key(t) for t in tasks]
    todo, todo_keys = [], []
    for k, t in zip(keys, tasks):
        if k not in memo and k not in todo_keys:
            todo.append(t)
            todo_keys.append(k)
    for k, r in zip(todo_keys, _run_tasks(todo, nproc, progress, pct, label)):
        memo[k] = r
    return [memo[k] for k in keys], len(tasks) - len(todo)


def processes(cfg):
    """0 = auto: up to 4 processes, one per two CPU cores; 1 = sequential."""
    if mp.current_process().daemon:              # a daemonic process may not have children — sequential
        return 1
    n = int(cfg.get('scenario_processes', 0) or 0)
    if n <= 0:
        n = min(4, max(1, (os.cpu_count() or 1) // 2))
    return max(1, n)


def _run_tasks(tasks, nproc, progress=None, pct=(60, 88), label='Варіанти'):
    if not tasks:
        return []
    out = [None] * len(tasks)
    a, b = pct
    if nproc <= 1 or len(tasks) == 1:
        for i, t in enumerate(tasks):
            out[i] = _worker(t)
            if progress:
                progress(a + int((b - a) * (i + 1) / len(tasks)), f'{label}: {i + 1}/{len(tasks)}')
        return out
    cpu = os.cpu_count() or 1
    det = all(str((t['settings'].get('solver') or {}).get('deterministic', 'Ні')) == 'Так' for t in tasks)
    for t in ([] if det else tasks):              # детермінований режим: кількість потоків не залежить від ПК
        t['settings'] = dict(t['settings'], solver=dict(t['settings'].get('solver', {}), workers=max(1, cpu // nproc)))
    with ProcessPoolExecutor(max_workers=min(nproc, len(tasks)), mp_context=mp.get_context('spawn')) as ex:
        fut = {ex.submit(_worker, t): i for i, t in enumerate(tasks)}
        done = 0
        for f in as_completed(fut):
            i = fut[f]
            try:
                out[i] = f.result()
                if TM.current() is not None and isinstance(out[i], dict):
                    TM.current().absorb(out[i].get('timing'))
            except Exception as e:               # broken worker / pickling — reported as a failed scenario
                out[i] = dict(ok=False, err=str(e))
            done += 1
            if progress:
                progress(a + int((b - a) * done / len(tasks)), f'{label}: {done}/{len(tasks)} (процесів: {nproc})')
    return out


# ---------------- rows ----------------

def _num(s, k):
    return s[k] if s else None


def _row(no, name, ov, kind, res=None, method='', expected='', apply=None, note=''):
    """Internal row. res: result of _eval_one or None (not recalculated)."""
    s = res['s'] if res and res.get('ok') else None
    return dict(no=no, name=name, ov=ov, kind=kind, s=s, method=method or (res.get('method') if res and res.get('ok') else ''),
                proven=(res.get('proven') if s else None), sets=(res.get('sets') if s else None),
                printed=(res.get('printed') if s else None), err=(res.get('err') if res and not res.get('ok') else None),
                expected=expected, apply=apply, note=note, concl='', grade='', changed='')


def _ov_text(ov):
    return json.dumps(ov, ensure_ascii=False) if ov else '—'


def _what_changed(r, main_r, no):
    if not r['s'] or not main_r['sets']:
        return ''
    req = {n: q for n, q in main_r['req'].items()}
    dev_main = {n for n, v in main_r['printed'].items() if v != req[n]}
    dev = {n for n, v in r['printed'].items() if v != req.get(n)}
    pairs = lambda sets: {frozenset((a, b)) for st in sets for i, a in enumerate(st) for b in st[i + 1:]}
    pm, ps = pairs(main_r['sets']), pairs(r['sets'])
    tag = lambda n: f'#{no.get(n, 0):02d}'
    out = []
    if dev - dev_main:
        out.append('допуск: ' + ', '.join(sorted(tag(n) for n in dev - dev_main)))
    if dev_main - dev:
        out.append('точно в кількість: ' + ', '.join(sorted(tag(n) for n in dev_main - dev)))
    new = sorted('+'.join(sorted(tag(n) for n in pr)) for pr in ps - pm)
    if new:
        out.append('нові пари на аркуші: ' + ', '.join(new[:4]) + (f' (+{len(new) - 4})' if len(new) > 4 else ''))
    gone = len(pm - ps)
    if gone:
        out.append(f'розділено пар: {gone}')
    return '; '.join(out) or 'розкладка та сама'


def _conclusion(r, m):
    s = r['s']
    if s['viol']:
        return 'є порушення допуску — без поступок не застосовувати'
    dt, dg = s['types'] - m['types'], s['good'] - m['good']
    if dt < 0 and dg <= 0:
        return 'краще за всіма показниками'
    if dt < 0:
        return f'−{-dt} тип. за +{dg} чистих аркушів ({dg / -dt:.0f} аркушів на тип)'
    if dt == 0 and dg < 0:
        return f'та сама кількість типів, −{-dg} чистих аркушів'
    if dt == 0 and dg == 0:
        return 'без змін'
    if dt == 0:
        return f'та сама кількість типів, +{dg} чистих аркушів — гірше'
    if dg < 0:
        return f'+{dt} тип. за −{-dg} чистих аркушів'
    return 'гірше за всіма показниками'


def pareto_rows(rows):
    """Rows with numbers that are not dominated by another row on (types, clean sheets, violations) — all minimised."""
    num = [r for r in rows if r['s']]
    key = lambda r: (r['s']['types'], r['s']['good'], r['s']['viol'])
    best, dom = set(), {}
    for r in num:
        a = key(r)
        worse = [o for o in num if o is not r and all(x <= y for x, y in zip(key(o), a)) and key(o) != a]
        if worse:
            dom[r['no']] = min(worse, key=key)['no']
        else:
            best.add(r['no'])
    return best, dom


def _finalize(rows, main_r, parts):
    m = main_r['s']
    no = {x['PartName']: x['No'] for x in parts}
    main_r['req'] = {x['PartName']: x['RequiredQty'] for x in parts}
    best, dom = pareto_rows(rows)
    for r in rows:
        if r['s'] and r is not main_r:
            r['concl'] = r['concl'] or _conclusion(r, m)
            r['changed'] = _what_changed(r, main_r, no)
        if r['s']:
            r['grade'] = PARETO if r['no'] in best else f"гірший за №{dom[r['no']]}"
    main_r['concl'] = 'основний результат'
    cands = [r for r in rows[1:] if r['s'] and not r['s']['viol'] and r['s']['types'] < m['types']]
    if cands:
        star = min(cands, key=lambda r: ((r['s']['good'] - m['good']) / (m['types'] - r['s']['types']), r['s']['types']))
        star['concl'] = '★ найвигідніше скорочення типів: ' + star['concl']


def as_list(r, m):
    s = r['s']
    if s:
        def d(k):
            x = s[k] - m[k]
            return f'{x:+d}' if x else '0'
        diff = f"типів {d('types')}, чистих аркушів {d('good')}, надтираж {d('over')} шт"
        nums = [s['types'], s['good'], s['over'], s['under'], s['viol'],
                'OK' if s['viol'] == 0 else 'Є порушення', diff, s['good'] - m['good']]
        proven = PROVEN_YES if r['proven'] else PROVEN_NO
    else:
        nums = ['—'] * 5 + [('Помилка: ' + r['err']) if r['err'] else '—', '—', '—']
        proven = '—'
    return [r['no'], r['name'], _ov_text(r['ov']), r['method'] or NOT_RECALC] + nums + \
        [proven, r['changed'], r['concl'] or r['note'], r['grade']]


# ---------------- main entry ----------------

def run(parts, p, main_types, info, settings, progress=None):
    """Returns dict(rows=[internal rows], main=summary). rows[0] = main result."""
    from engine import processor as E
    cfg = E.solver_config(settings)
    nproc = processes(cfg)
    main_s = E._summary(main_types, parts, p)
    main_r = _row(1, 'Основний результат', {}, 'main', method=info['method'])
    main_r.update(s=main_s, proven=bool(len(main_types) == info['lower_bound'] and info['proven_all']),
                  sets=[sorted(t['Counts']) for t in main_types], printed=dict(E.printed(main_types)))
    base = dict(parts=parts, p=p, settings=settings, warm=main_types)
    rows, tasks, slots = [main_r], [], []

    def add(row, task):
        rows.append(row)
        if task is not None:
            tasks.append(task)
            slots.append(row)

    add(_row(2, 'Стандартні параметри (той самий метод, короткий ліміт часу)', {}, 'std'), dict(base, ov=None))
    add(_row(3, 'Без точної моделі (лише евристика)', {'solver.enabled': False}, 'heur'),
        dict(base, ov=None, warm=None, settings=dict(settings, solver=dict(settings.get('solver', {}), enabled=False))))
    base_cm = E.compat_matrix(parts, p)
    singles = []
    i = 4
    for name, ov, kind in E.scenario_list(p):
        if all(p.get(k) == v for k, v in ov.items()):
            add(_row(i, name + ' (= стандартний)', ov, 'same', note='збігається з поточними параметрами'), None)
        elif kind == 'switch' and E.compat_matrix(parts, E.with_overrides(p, ov)) == base_cm:
            add(_row(i, name, ov, 'noeffect',
                     note='не впливає на це замовлення: жодна пара деталей не змінює сумісність'), None)
        elif E.with_overrides(p, ov)['UseMakereadyNorms'] == 'Так' and not p.get('_Norms'):
            add(_row(i, name, ov, 'nonorms', note='Немає файла норм'), None)
        else:
            r = _row(i, name, ov, 'param', apply=dict(ov))
            add(r, dict(base, ov=ov))
            if len(ov) == 1 and next(iter(ov)) in E.SWITCH_KEYS + ['FoilClicheMix']:
                singles.append(r)
        i += 1
    # advisor rows (individual tolerances — not applicable as program parameters)
    no = {x['PartName']: x['No'] for x in parts}
    for res_row in info.get('reserve', []):
        for key, tol in res_row.get('struct', {}).items():
            if key.startswith('plan_'):
                continue
            gnames = {x['PartName'] for x in res_row['comp']}
            warm_adv = ([t for t in main_types if not set(t['Counts']) & gnames]
                        + [dict(t) for t in res_row['struct'].get('plan_' + key) or []])
            mod = []
            for x in parts:
                y = dict(x)
                if x['PartName'] in tol:
                    up, dn = tol[x['PartName']]
                    if up is not None:
                        y['PartTolPlusPct'] = up
                    if dn is not None:
                        y['PartTolMinusPct'] = dn
                mod.append(y)
            desc = '; '.join(f"#{no[n]:02d} " + ', '.join(filter(None, [f'угору {u} %' if u is not None else '',
                                                                          f'униз {d} %' if d is not None else '']))
                             for n, (u, d) in sorted(tol.items(), key=lambda kv: no[kv[0]]))
            add(_row(i, f'Порада групи {res_row["no"]}, варіант {"А" if key == "A" else "Б"}: {desc}',
                     {'індивідуальний допуск': desc}, 'advice', expected=main_s['types'] - 1),
                dict(base, parts=mod, ov=None, warm=warm_adv))
            i += 1
    memo = {}
    with TM.stage('Сценарії по одному параметру', count=len(tasks)):
        res1, reused1 = _run_unique(tasks, nproc, memo, progress, (60, 80), 'Варіанти')
    for r, res in zip(slots, res1):
        r.update(_row(r['no'], r['name'], r['ov'], r['kind'], res, expected=r['expected'], apply=r['apply']))
    for r in rows:
        if r['kind'] == 'advice' and r['s']:
            r['note'] = 'індивідуальний допуск — колонки PartTolPlusPct / PartTolMinusPct у вхідному файлі'
    # v3.6.0: результати сценаріїв «один параметр = значення» (той самий набір деталей і старт) — для пошуку N / допуску;
    # у відтворюваному режимі пошук не перераховує ці значення вдруге
    known = {}            # v3.6.1: {канонічні параметри: результат} — для пошуку мінімального N / допуску
    if all(str((t['settings'].get('solver') or {}).get('deterministic', 'Ні')) == 'Так' for t in tasks):
        for t_, res_ in zip(tasks, res1):
            if (t_['parts'] is parts and t_.get('warm') is main_types and t_['settings'] is settings
                    and res_ and res_.get('ok')):
                known.setdefault(effective_params(parts, p, t_.get('ov')),
                                 {kk: vv for kk, vv in res_.items() if kk != 'timing'})
    # pairs of the switches that changed the result most
    tasks2, slots2 = [], []
    good_singles = sorted((r for r in singles if r['s']), key=lambda r: (r['s']['viol'], r['s']['types'], r['s']['good']))[:5]
    pairs = []
    for a in range(len(good_singles)):
        for b in range(a + 1, len(good_singles)):
            ka, kb = next(iter(good_singles[a]['ov'])), next(iter(good_singles[b]['ov']))
            if ka != kb:
                pairs.append((good_singles[a], good_singles[b]))
    for ra, rb in pairs[:cfg['pair_scenarios']]:
        ov = dict(ra['ov'], **rb['ov'])
        r = _row(i, f'Пара: {ra["name"]} + {rb["name"]}', ov, 'pair', apply=dict(ov))
        rows.append(r)
        tasks2.append(dict(base, ov=ov))
        slots2.append(r)
        i += 1
    # searches: minimal N / minimal tolerance (binary search; every search is one task)
    if cfg['search_enabled'] == 'Так':
        viol = main_s['viol'] > 0
        n_cur, n_parts = int(p['TolPartsMax']), len(parts)
        searches = []
        if viol:
            searches.append(('TolPartsMax', n_cur + 1, n_parts, 'noviol',
                             'Пошук: мінімальне N деталей з допуском без порушень'))
        else:
            searches.append(('TolPartsMax', 0, n_cur, 'noviol', 'Пошук: найменше достатнє N деталей з допуском'))
        goal = 'noviol' if viol else 'fewer'
        what = 'без порушень' if viol else 'для −1 типу'
        searches.append(('TolerancePlusPct', int(math.floor(p['TolerancePlusPct'])) + 1, 50, goal,
                         f'Пошук: мінімальний допуск угору {what}'))
        searches.append(('ToleranceMinusPct', int(math.floor(p['ToleranceMinusPct'])) + 1, 30, goal,
                         f'Пошук: мінімальний допуск униз {what}'))
        for key, lo, hi, g, name in searches:
            r = _row(i, name, {}, 'search')
            r['search'] = dict(key=key, lo=lo, hi=hi, goal=g)
            rows.append(r)
            tasks2.append(dict(base, kind='search', key=key, lo=lo, hi=hi, goal=g, base_types=main_s['types'],
                               known=known))
            slots2.append(r)
            i += 1
    with TM.stage('Пари перемикачів і пошук N / допуску', count=len(tasks2)):
        res2, reused2 = _run_unique(tasks2, nproc, memo, progress, (80, 88), 'Пари і пошук')
    for r, res in zip(slots2, res2):
        if r['kind'] == 'search':
            sr = r['search']
            cur = p[sr['key']]
            unit = '' if sr['key'] == 'TolPartsMax' else ' %'
            if res.get('ok') and res.get('found') is not None:
                ov = {sr['key']: res['found']}
                r.update(_row(r['no'], r['name'], ov, 'search', res['res'], apply=dict(ov)))
                r['concl'] = (f"{E.PARAM_LABELS[sr['key']]} = {res['found']}{unit} (зараз {cur:g}{unit}); "
                              f"перевірено значень: {res['evals']}; статус: знайдено за ліміт — менше значення за "
                              f"коротким лімітом часу не спрацювало, але неможливість не доведено")
            else:
                r.update(_row(r['no'], r['name'], {sr['key']: f"{sr['lo']}…{sr['hi']}"}, 'search',
                              method='пошук без результату'))
                r['note'] = (f"статус: не встановлено — у межах {sr['lo']}–{sr['hi']}{unit} за коротким лімітом часу "
                             f"не знайдено; це НЕ доводить, що такого допуску недостатньо (збільште ліміт варіантів)"
                             if sr['lo'] <= sr['hi'] else 'немає значень для перевірки')
        else:
            r.update(_row(r['no'], r['name'], r['ov'], r['kind'], res, apply=r['apply']))
    _finalize(rows, main_r, parts)
    E._CACHE.clear()
    return dict(rows=rows, main=main_s, processes=nproc, computed=len(memo) or len(tasks) + len(tasks2),
                reused=reused1 + reused2)


# ---------------- output ----------------

def write_sheets(wb, scen, locale='uk'):
    from engine import processor as E
    from openpyxl.utils import get_column_letter as gl
    rows, m = scen['rows'], scen['main']
    data = [as_list(r, m) for r in rows]
    sheets = E.localized_sheets(locale)
    ws = E.add_sheet(wb, sheets['variants'], HEAD, data,
                     {'Сценарій': 44, 'Змінено': 36, 'Метод': 22, 'Різниця від основного': 34, 'Що змінилось': 46,
                      'Висновок': 48, 'Оцінка': 20, 'Мінімум доведено': 18})
    ci = {h: k + 1 for k, h in enumerate(HEAD)}
    for rr in range(2, ws.max_row + 1):
        grade = str(ws.cell(rr, ci['Оцінка']).value or '')
        if str(ws.cell(rr, ci['Висновок']).value or '').startswith('★') or grade == PARETO:
            for c in range(1, len(HEAD) + 1):
                ws.cell(rr, c).fill = PatternFill('solid', fgColor=GREEN)
        elif grade.startswith('гірший'):
            for c in range(1, len(HEAD) + 1):
                ws.cell(rr, c).font = Font(name='Arial', color=GREY)
    # chart: types ↔ clean sheets (Pareto first, then the rest — two series)
    pts = [r for r in rows if r['s']]
    pts.sort(key=lambda r: (r['grade'] != PARETO, r['s']['types'], r['s']['good']))
    cs = E.add_sheet(wb, sheets['variant_chart'], ['№', 'Сценарій', 'Типів аркушів', 'Чистих аркушів', 'Порушень допуску', 'Оцінка'],
                     [[r['no'], r['name'], r['s']['types'], r['s']['good'], r['s']['viol'], r['grade']] for r in pts],
                     {'Сценарій': 50, 'Оцінка': 20})
    if pts:
        from engine.i18n_keys import translate_text as _tt
        _t = lambda v: _tt(locale, ('excel_text', 'ui_text'), v)      # v3.8.1: підписи діаграми мовою запуску
        ch = ScatterChart()
        ch.title = _t('Типи аркушів ↔ чисті аркуші (зелені — найкращі, Парето)')
        ch.style = 13
        ch.x_axis.title = _t('Типів аркушів')
        ch.y_axis.title = _t('Чистих аркушів')
        ch.height, ch.width = 11, 22
        n_best = sum(1 for r in pts if r['grade'] == PARETO)
        for lo, hi, title, color in ((2, 1 + n_best, 'Найкращі (Парето)', '2E7D32'),
                                     (2 + n_best, 1 + len(pts), 'Інші', 'A6A6A6')):
            if hi < lo:
                continue
            xs = Reference(cs, min_col=3, min_row=lo, max_row=hi)
            ys = Reference(cs, min_col=4, min_row=lo, max_row=hi)
            se = Series(ys, xs, title=_t(title))
            se.marker.symbol = 'circle'
            se.marker.size = 8
            se.marker.graphicalProperties.solidFill = color
            se.marker.graphicalProperties.line.solidFill = color
            se.graphicalProperties.line.noFill = True
            ch.series.append(se)
        cs.add_chart(ch, f'{gl(8)}2')
    return ws


def to_json(scen, locale='uk'):
    """Machine-readable scenarios plus separate localized display labels."""
    if not scen:
        return []
    from engine.i18n_keys import translate_text

    def display(value):
        return translate_text(locale, ('variant_text', 'excel_text', 'ui_text'), value)

    out = []
    for r in scen['rows']:
        s = r['s']
        apply_note = ('' if r['apply'] else
                      'індивідуальний допуск — задається колонками PartTolPlusPct / PartTolMinusPct у вхідному файлі'
                      if r['kind'] == 'advice' else 'не є параметром програми'
                      if r['kind'] in ('main', 'std', 'heur') else 'немає значень для застосування')
        conclusion = r['concl'] or r['note']
        out.append(dict(no=r['no'], name=r['name'], kind=r['kind'], apply=r['apply'],
                        apply_note=apply_note,
                        types=s['types'] if s else None, good=s['good'] if s else None, viol=s['viol'] if s else None,
                        proven=r['proven'], grade=r['grade'], expected=r['expected'] if r['expected'] != '' else None,
                        concl=conclusion, changed=r['changed'],
                        locale=locale,
                        display=dict(name=display(r['name']), apply_note=display(apply_note),
                                     grade=display(r['grade']), conclusion=display(conclusion),
                                     changed=display(r['changed']))))
    return out


def top(vjson, n=3):
    """Best variants for the program window: no violations, Pareto, differ from the main result."""
    if not vjson:
        return []
    m = vjson[0]
    c = [v for v in vjson[1:] if v['types'] is not None and not v['viol'] and v['grade'] == PARETO
         and (v['types'], v['good']) != (m['types'], m['good']) and v['kind'] not in ('std', 'heur')]
    c.sort(key=lambda v: (v['types'], v['good'], v['kind'] == 'search'))
    out, seen = [], set()
    for v in c:                                   # one line per result (a search may repeat a scenario)
        if (v['types'], v['good']) not in seen:
            seen.add((v['types'], v['good']))
            out.append(v)
    return out[:n]


def apply_overrides(params, ov, settings=None):
    """Parameters of the program with a variant applied — validated by the engine (SSOT). Returns a new dict."""
    from engine import processor as E
    if not ov:
        raise ValueError('Цей варіант не можна застосувати як параметри програми')
    bad = [k for k in ov if k not in E.DEFAULTS]
    if bad:
        raise ValueError('Не є параметрами програми: ' + ', '.join(bad))
    new = dict(params, **ov)
    E.check_gui_parameters(new, settings or {})
    return new

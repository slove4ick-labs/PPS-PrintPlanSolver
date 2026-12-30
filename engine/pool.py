"""v3.1.0: пул розкладок + головна модель вибору (як у «label printing problem»), кеш розв'язків,
комбінована нижня межа, альтернативні розкладки, аналіз «що заважає». Engine only (no GUI), offline.

Пул: усі допустимі розкладки (склад аркуша + позиції), які дали евристика, CP-SAT, кеш і генерація
(одна деталь, пари деталей). Головна модель (CP-SAT, лінійна, бо склад розкладки фіксований):
  y_j ∈ {0,1}, n_j ∈ [Min·y_j, U·y_j];  printed_i = Σ_j c_ij · n_j ∈ [lower_i, upper_i]
  «точно в кількість» для всіх, крім N деталей (на склад — надлишок не рахується);  Σ_{j∋i} y_j ≤ MaxTypesPerPart
  не більше одного неповного аркуша; норми приладки — інтервали тиражу.
Фаза A: мінімум «зайвих» відхилень, потім типів. Фаза B: мінімум аркушів (чисті + приладка).
"""
import hashlib
import json
import os
from pathlib import Path

from engine import timing as _timing      # v3.6.0: заміри часу

try:
    from ortools.sat.python import cp_model
except ImportError:                     # pragma: no cover
    cp_model = None


# ---------------- pool ----------------

def _sig(t):
    return tuple(sorted(t['Counts'].items())), int(t.get('Empty', 0))


def collect(comp, p, sources, gen_pairs=True, limit=600):
    """Допустимі розкладки для групи comp: з джерел (списки типів) + одна деталь + пари деталей. Дублікати складу — один раз."""
    from engine import processor as E
    by = {x['PartName']: x for x in comp}
    names = set(by)
    out, seen = [], set()

    def add(t):
        if not t or not t.get('Counts') or not set(t['Counts']) <= names:
            return
        st = {'Flows': [list(fl) for fl in t['Flows']], 'Counts': dict(t['Counts'])}
        E.derive(st, by, p)
        if not E.validate_type(st, by, p):
            return
        k = _sig(st)
        if k in seen or len(out) >= limit:
            return
        seen.add(k)
        out.append(st)

    for src in sources:
        for t in src or []:
            add(t)
    E._CACHE.clear()
    gens = [[x] for x in comp]
    if gen_pairs and len(comp) <= 25:
        gens += [[a, b] for i, a in enumerate(comp) for b in comp[i + 1:] if E.compatible([a, b], p)]
    for g in gens:
        if len(out) >= limit:
            break
        st = E.build_type(g, p)[0]
        add(st)
    E._CACHE.clear()
    return out


def master(comp, p, patterns, kmax, time_limit, workers=8, hint=None):
    """Вибір розкладок з пулу і тиражів. Повертає dict(state, types, k, excess)."""
    from engine import processor as E
    from engine.cpsat_solver import configure, elapsed, _norm_intervals
    if cp_model is None or not patterns:
        return dict(state='unavailable', types=None, k=None, excess=None)
    I = comp
    J = patterns
    m = max(1, p['MinSheetsPerType'])
    U = max(m, max(x['RequiredQty'] for x in I))
    md = cp_model.CpModel()
    y = [md.NewBoolVar(f'y{j}') for j in range(len(J))]
    n = [md.NewIntVar(0, U, f'n{j}') for j in range(len(J))]
    for j in range(len(J)):
        md.Add(n[j] >= m).OnlyEnforceIf(y[j])
        md.Add(n[j] == 0).OnlyEnforceIf(y[j].Not())
    md.Add(sum(y) <= max(1, kmax))
    part_emp = [j for j, t in enumerate(J) if t.get('Empty')]
    if part_emp:
        md.Add(sum(y[j] for j in part_emp) <= 1)
    lim = E.types_limit(p)
    n_allow = p.get('TolPartsMax', 0)
    devs = []
    for i, x in enumerate(I):
        nm = x['PartName']
        js = [j for j, t in enumerate(J) if t['Counts'].get(nm)]
        if not js:
            return dict(state='infeasible', types=None, k=None, excess=None)
        pr = sum(J[j]['Counts'][nm] * n[j] for j in js)
        lo, hi = E.bounds(x, p)
        md.Add(pr >= lo)
        if not E.is_stock(x, p):
            md.Add(pr <= min(hi, sum(J[j]['Counts'][nm] for j in js) * U))
        if lim > 0:
            md.Add(sum(y[j] for j in js) <= lim)
        if n_allow < len(I):
            v = md.NewBoolVar(f'v{i}')
            if E.is_stock(x, p):
                md.Add(pr >= x['RequiredQty']).OnlyEnforceIf(v.Not())
            else:
                md.Add(pr == x['RequiredQty']).OnlyEnforceIf(v.Not())
            devs.append(v)
    e = md.NewIntVar(0, len(I), 'e')
    md.Add(e >= sum(devs) - n_allow) if devs else md.Add(e == 0)
    mrs = []
    groups, intervals = _norm_intervals(p, U)
    if intervals:
        for j, t in enumerate(J):
            g = next((c for c in groups if c >= t['ColorCount']), groups[-1])
            ib = [md.NewBoolVar(f'i{j}_{q}') for q in range(len(intervals))]
            md.Add(sum(ib) == 1).OnlyEnforceIf(y[j])
            md.Add(sum(ib) == 0).OnlyEnforceIf(y[j].Not())
            mr = md.NewIntVar(0, U, f'mr{j}')
            for q, (a, b, norms) in enumerate(intervals):
                md.Add(n[j] >= a).OnlyEnforceIf(ib[q])
                md.Add(n[j] <= b).OnlyEnforceIf(ib[q])
                md.Add(10000 * mr >= round(norms[g] * 100) * n[j]).OnlyEnforceIf(ib[q])
            mrs.append(mr)
    if hint:
        hs = {_sig(t): t['NumSheets'] for t in hint}
        for j, t in enumerate(J):
            v = hs.get(_sig(t), 0)
            md.AddHint(y[j], 1 if v else 0)
            md.AddHint(n[j], min(v, U))
    issued = sum(n) + sum(mrs)
    solver = cp_model.CpSolver()
    configure(solver, p, workers, max(1.0, time_limit * 0.5))
    md.Minimize((len(J) + 1) * e + sum(y))
    st = solver.Solve(md)
    _timing.solver_call(solver.StatusName(st), solver)            # v3.6.0: заміри
    if st == cp_model.INFEASIBLE:
        return dict(state='infeasible', types=None, k=None, excess=None)
    if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return dict(state='unknown', types=None, k=None, excess=None)
    kstar, estar = sum(solver.Value(v) for v in y), solver.Value(e)
    keep = [(j, solver.Value(n[j])) for j in range(len(J)) if solver.Value(y[j])]
    md.ClearHints()
    for j in range(len(J)):
        md.AddHint(y[j], solver.Value(y[j]))
        md.AddHint(n[j], solver.Value(n[j]))
    md.ClearObjective()
    md.Add(sum(y) <= kstar)
    md.Add(e <= estar)
    big = max(1, kmax) * U * 2 + 1                  # v3.3.0: спершу менше деталей з допуском, потім аркуші
    md.Minimize(big * sum(devs) + issued if devs else issued)
    configure(solver, p, workers, max(1.0, time_limit - elapsed(solver, p)))
    st2 = solver.Solve(md)
    _timing.solver_call(solver.StatusName(st2), solver)
    if st2 in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        keep = [(j, solver.Value(n[j])) for j in range(len(J)) if solver.Value(y[j])]
    types = [dict(J[j], NumSheets=nv) for j, nv in keep]
    return dict(state='optimal' if st == cp_model.OPTIMAL else 'feasible', types=types, k=len(types), excess=estar)


# ---------------- lower bound ----------------

def lower_bound(comp, p):
    """Комбінована гарантована нижня межа кількості типів: (межа, пояснення).
    1) найбільша множина попарно несумісних деталей; 2) ємність аркуша: кожна деталь займає ≥ 1 позицію;
    3) потоки фольги: кожна одиниця стовпця (елемент або матеріал) потребує ≥ 1 стовпця, стовпців з фольгою на аркуші ≤ ліміту."""
    from engine import processor as E
    clique = E.type_lower_bound(comp, p)
    cap = -(-len(comp) // p['PartsPerSheet'])
    units = {E.flow_key(x, p) for x in comp if x.get('Foil')}
    ffl = max(1, p['FoilFlowLimit'])
    foil = -(-len(units) // ffl) if units else 0
    lb = max(clique, cap, foil, 1)
    why = {clique: 'несумісні деталі', cap: 'ємність аркуша', foil: 'потоки фольги'}
    return lb, why.get(lb, 'несумісні деталі')


# ---------------- cache ----------------

CACHE_KEEP = 8
_PART_KEYS = ('PartName', 'RequiredQty', 'Colors', 'BackColors', 'Lacquer_VD', 'Lacquer_VD2', 'BackVD', 'BackVD2',
              'Lacquer_UF', 'BackUF', 'Foil',
              '_Mat', 'Embossing', 'Debossing', '_FoilMax', 'PartTolPlusPct', 'PartTolMinusPct')


def cache_dir():
    from engine.processor import project_root
    return project_root() / 'cache' / 'plans'


def group_key(comp):
    # v3.10.0: ліміт кліше конгреву — лише коли заданий (ключі старих кешів без нього не змінюються)
    data = [[str(x.get(k)) for k in _PART_KEYS] + ([f"emb:{x['_EmbMax']}"] if x.get('_EmbMax') is not None else [])
            for x in sorted(comp, key=lambda x: x['PartName'])]
    return hashlib.sha256(json.dumps(data, ensure_ascii=False).encode('utf-8')).hexdigest()


def cache_load(comp):
    f = cache_dir() / (group_key(comp) + '.json')
    try:
        data = json.loads(f.read_text(encoding='utf-8'))
        return [[dict(Flows=t['Flows'], Counts=t['Counts'], NumSheets=int(t['NumSheets'])) for t in plan]
                for plan in data.get('plans', [])]
    except Exception:                    # немає / пошкоджений кеш — просто без кешу
        return []


def cache_save(comp, types):
    if not types:
        return
    d = cache_dir()
    try:
        d.mkdir(parents=True, exist_ok=True)
        f = d / (group_key(comp) + '.json')
        plans = cache_load(comp)
        new = [dict(Flows=t['Flows'], Counts=t['Counts'], NumSheets=t['NumSheets']) for t in types]
        key = sorted((tuple(sorted(t['Counts'].items())), t['NumSheets']) for t in new)
        plans = [pl for pl in plans if sorted((tuple(sorted(t['Counts'].items())), t['NumSheets']) for t in pl) != key]
        plans = ([new] + plans)[:CACHE_KEEP]
        tmp = f.with_suffix('.tmp%d' % os.getpid())
        tmp.write_text(json.dumps(dict(plans=plans), ensure_ascii=False), encoding='utf-8')
        os.replace(tmp, f)
    except OSError:
        pass


def cache_clear():
    d = cache_dir()
    n = 0
    if d.exists():
        for f in d.glob('*.json'):
            try:
                f.unlink()
                n += 1
            except OSError:
                pass
    return n


def cache_plans_valid(comp, p):
    """Плани з кешу, допустимі за ПОТОЧНИХ параметрів (склад і позиції перевіряються заново)."""
    from engine import processor as E
    by = {x['PartName']: x for x in comp}
    out = []
    for plan in cache_load(comp):
        ok, ts = True, []
        for t in plan:
            if not set(t['Counts']) <= set(by):
                ok = False
                break
            st = {'Flows': [list(fl) for fl in t['Flows']], 'Counts': dict(t['Counts'])}
            E.derive(st, by, p)
            if not E.validate_type(st, by, p) or t['NumSheets'] < max(1, p['MinSheetsPerType']):
                ok = False
                break
            ts.append(dict(st, NumSheets=t['NumSheets']))
        if ok and ts and set().union(*(set(t['Counts']) for t in ts)) == set(by) and E.types_limit_ok(ts, p):
            out.append(ts)
    return out


# ---------------- alternatives (8) ----------------

def pair_set(types):
    out = set()
    for t in types:
        ns = sorted(t['Counts'])
        out |= {frozenset((a, b)) for i, a in enumerate(ns) for b in ns[i + 1:]}
    return out


def alternatives(comp, p, base, count, time_limit, workers, tol_pct):
    """До count інших розкладок групи з тією самою кількістю типів, без порушень, аркушів не більше ніж +tol_pct %."""
    from engine import processor as E
    from engine import cpsat_solver
    if not base or count <= 0 or not cpsat_solver.available() or any(t.get('Empty') for t in base):
        return []
    k = len(base)
    cap = int(E.issued_total(base, p) * (1 + tol_pct / 100.0))
    forbid, out = [pair_set(base)], []
    by = {x['PartName']: x for x in comp}
    for _ in range(count):
        r = cpsat_solver.solve_group(comp, p, k, time_limit, None, None, workers, exact_k=True,
                                     forbid=list(forbid), issued_cap=cap)
        t = r.get('types')
        if not t or not all(E.validate_type(x, by, p) for x in t) or not E.types_limit_ok(t, p):
            break
        if E.plan_key(t, comp, p)[:3] != (0, 0, 0):
            break
        out.append(t)
        forbid.append(pair_set(t))
    return out


# ---------------- blockers (10) ----------------

def blockers(comp, p, final_k, time_limit, workers, max_checks=40):
    """Яка деталь заважає скоротити тип: [(деталь, «без ліміту вгору», «без деталі»)]. Див. blockers_ex."""
    return blockers_ex(comp, p, final_k, time_limit, workers, max_checks)[0]


def blockers_ex(comp, p, final_k, time_limit, workers, max_checks=40):
    """v3.6.4: (рядки, статистика). Спершу — ядро неможливості CP-SAT (одна модель з припущеннями на кожну деталь):
    деталі поза ядром отримують «ні (доведено)» без окремого розрахунку, окремо перевіряються лише деталі з ядра —
    відповіді для ВСІХ деталей групи. Якщо за ліміт неможливість k − 1 типів не доведено — як у 3.6.3 (дві окремі
    перевірки на деталь, не більше max_checks / 2 деталей).
    v3.3.0 — три відповіді: YES (знайдено і перевірено план на 1 тип менше), NO (неможливість доведена точною моделлю),
    UNKNOWN (ліміт часу вичерпано — нічого не доведено)."""
    from engine import processor as E
    from engine import cpsat_solver
    if final_k <= 1 or not cpsat_solver.available():
        return [], dict(method='—', solves=0, core=None)
    r = cpsat_solver.solve_group(comp, p, final_k - 1, time_limit, None, None, workers, blk=max(1, max_checks - 1))
    if r.get('blockers') is not None:
        if r['state'] == 'feasible':                 # k − 1 типів можливо і без поступок — жодна деталь не «заважає»
            v = FREE if all(a == YES for a, _ in r['blockers'].values()) else UNKNOWN
            return ([(x, v, v) for x in comp],
                    dict(method='план на k − 1 типів без поступок', solves=r['solves'], core=0))
        return ([(x, *r['blockers'][x['PartName']]) for x in comp],
                dict(method='ядро неможливості', solves=r['solves'], core=r['core']))
    rows = []
    for x in comp[:max_checks // 2]:
        q = E.with_overrides(p, {'StockEnabled': 'Так', 'StockParts': frozenset({x['PartName']})})
        r1 = cpsat_solver.solve_group(comp, q, final_k - 1, time_limit, None, None, workers)
        a = _verdict(r1, final_k)
        rest = [y for y in comp if y is not x]
        b = NO
        if rest:
            r2 = cpsat_solver.solve_group(rest, p, final_k - 1, time_limit, None, None, workers)
            b = _verdict(r2, final_k)
        rows.append((x, a, b))
    return rows, dict(method='окремі перевірки', solves=r.get('solves', 1) + 2 * len(rows), core=None)


YES, NO, UNKNOWN = 'так: −1 тип', 'ні (доведено)', 'не встановлено (ліміт часу)'
FREE = 'не заважає: план на 1 тип менше існує і без поступок'      # v3.6.4


def _verdict(r, final_k):
    """v3.3.0: «ні» лише якщо точна модель ДОВЕЛА неможливість; ліміт часу — «не встановлено»."""
    if r.get('types') and not r.get('excess') and len(r['types']) <= final_k - 1:
        return YES
    if r.get('state') == 'infeasible' or (r.get('excess') and r.get('proven')):
        return NO
    return UNKNOWN


# ---------------- local refinement / LNS (v3.2.0, порада 2) ----------------

def neighborhoods(types, comp, p, size):
    """Детерміновані околи: набори з 2–3 типів аркушів. Спершу типи з найбільшим надтиражем, далі типи зі спільними
    деталями (перерозподіл між ними найчастіше дає виграш), далі «ковзне вікно» за тиражем."""
    from engine import processor as E
    req = {x['PartName']: x['RequiredQty'] for x in comp}
    pr = E.printed(types)
    waste = []
    for i, t in enumerate(types):
        w = sum(max(0, pr[n] - req.get(n, 0)) * c / max(1, sum(t['Counts'].values())) for n, c in t['Counts'].items())
        waste.append((-w, -t['NumSheets'], i))
    order = [i for _, _, i in sorted(waste)]
    out, seen = [], set()

    def add(ix):
        key = tuple(sorted(set(ix)))
        if 2 <= len(key) and key not in seen:
            seen.add(key)
            out.append(list(key))
    for i in order:
        share = sorted((j for j in range(len(types)) if j != i and set(types[i]['Counts']) & set(types[j]['Counts'])),
                       key=lambda j: order.index(j))
        add([i] + share[:size - 1])
        for j in order:
            if j != i:
                add([i, j] + [k for k in order if k not in (i, j)][:max(0, size - 2)])
                break
    for a in range(len(order)):
        add(order[a:a + size])
    return out


def lns(comp, p, types, budget, workers, size=3, progress=None):
    """Локальне доуточнення: фіксуємо всі типи, крім 2–3, і точно перераховуємо лише їх (CP-SAT з урахуванням тиражу
    зафіксованих типів). Приймається лише план, кращий за поточний за повною ієрархією (порушення → типи → аркуші).
    budget — ліміт часу на всю групу (детермінований час у відтворюваному режимі). Повертає (типи, статистика)."""
    from engine import processor as E
    from engine import cpsat_solver
    stats = dict(steps=0, accepted=0, before_types=len(types), before_issue=E.issued_total(types, p))
    if not cpsat_solver.available() or len(types) < 2 or budget <= 0:
        return types, stats
    by = {x['PartName']: x for x in comp}
    n_all = E.deviators_allowed(p)
    cur = [dict(t) for t in types]
    cur_key = E.plan_key(cur, comp, p)
    hoods = neighborhoods(cur, comp, p, size)
    per = max(2.0, budget / max(1, min(len(hoods), 12)))
    spent, i = 0.0, 0
    while spent + per <= budget + 1e-9 and i < len(hoods):
        F = [k for k in hoods[i] if k < len(cur)]
        i += 1
        if len(F) < 2:
            continue
        free = [cur[k] for k in F]
        fixed = [t for k, t in enumerate(cur) if k not in F]
        names = set().union(*(set(t['Counts']) for t in free))
        sub = [x for x in comp if x['PartName'] in names]
        base_print = E.printed(fixed)
        base_types = {}
        for t in fixed:
            for n in t['Counts']:
                base_types[n] = base_types.get(n, 0) + 1
        out_parts = [x for x in comp if x['PartName'] not in names]
        dev_out = sum(1 for x in out_parts if E.is_deviation(x, base_print[x['PartName']], p))
        ov = {'TolPartsMax': max(0, n_all - dev_out)}
        if any(t.get('Empty') for t in fixed):
            ov['AllowPartialSheet'] = 'Ні'          # не більше одного неповного аркуша в групі
        q = E.with_overrides(p, ov)
        q['_Norms'], q['_ShortFoil'], q['_Det'] = p.get('_Norms'), p.get('_ShortFoil'), p.get('_Det')
        stats['steps'] += 1
        spent += per
        if progress:
            progress(f'Доуточнення: крок {stats["steps"]} (типи {", ".join(str(k + 1) for k in F)})')
        r = cpsat_solver.solve_group(sub, q, len(F), per, None, free, workers,
                                     base_print={n: base_print[n] for n in names}, base_types=base_types)
        new = r.get('types')
        if not new:
            continue
        cand = fixed + new
        if not all(E.validate_type(t, by, p) for t in new) or not E.types_limit_ok(cand, p):
            continue
        k_new = E.plan_key(cand, comp, p)
        if k_new < cur_key:
            cur, cur_key = cand, k_new
            stats['accepted'] += 1
            hoods = neighborhoods(cur, comp, p, size)      # нові околи навколо покращеного плану
            i = 0
    stats.update(after_types=len(cur), after_issue=E.issued_total(cur, p))
    return cur, stats

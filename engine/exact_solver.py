"""Run-indexed MILP model of one group (PuLP; backends HiGHS or CBC, both offline) + compatibility groups.

Used as the fallback after CP-SAT and for the advisor (soft tolerance model).
  u_r ∈ ℤ≥0  sheet types with run r (R = candidate runs);  c_ir ∈ ℤ≥0 positions of part i on them;  Σ_i c_ir = Positions·u_r
  printed_i = Σ_r r·c_ir ;  lower_i ≤ printed_i ≤ upper_i   (soft only in the advisor)
  exact quantity unless dv_i = 1;  e ≥ Σ dv_i − N (N = TolPartsMax; soft, hard in the advisor);  c_ir ≤ cap_i·u_r
  pairwise-incompatible parts never share a run group; colours ≤ MaxColors; foil in whole flows, one material per flow.
  v3.0.6: Σ_r m_ir ≤ MaxTypesPerPart (necessary condition); the extracted plan is re-checked per sheet type
  (a run group may hold several types) and rejected if a part stands on more types than allowed.
Phase A: min Σ u. Phase B: Σ u fixed, min allowed deviations, then min Σ r·u_r.
«Optimal» = minimum PROVEN among the candidate runs.
"""
import math
from collections import Counter

from engine import timing as _timing      # v3.6.1: заміри (виклики PuLP/HiGHS/CBC)

_STATUS = {}
try:                                # static import, optional dependency
    import pulp
    if not hasattr(pulp, 'PULP_CBC_CMD'):   # PuLP 4.x changed the API; requirements pin pulp<4
        _STATUS.update(highs='PuLP 4.x не підтримується (потрібна pulp<4)', cbc='PuLP 4.x не підтримується (потрібна pulp<4)')
        pulp = None
except ImportError as _e:           # pragma: no cover - depends on installation
    pulp = None
    _STATUS.update(highs=f'PuLP не встановлено ({_e})', cbc=f'PuLP не встановлено ({_e})')
_BACKENDS = None


def available():
    return pulp is not None


def backends():
    """Available MILP backends in order of preference (cached). Reason of a missing one — backend_status()."""
    global _BACKENDS
    if _BACKENDS is not None:
        return list(_BACKENDS)
    out = []
    if pulp is not None:
        try:
            import highspy  # noqa: F401  — PuLP/HiGHS працює через highspy; показуємо справжню причину збою
            if pulp.HiGHS(msg=False).available():
                out.append('highs')
            else:
                _STATUS['highs'] = 'PuLP не бачить highspy'
        except Exception as e:                      # ImportError або конфлікт нативних бібліотек
            _STATUS['highs'] = f'highspy не завантажився: {type(e).__name__}: {str(e)[:120]}'
        try:
            if pulp.PULP_CBC_CMD(msg=False).available():
                out.append('cbc')
            else:
                _STATUS['cbc'] = 'немає виконуваного файла CBC у пакеті pulp'
        except Exception as e:
            _STATUS['cbc'] = f'{type(e).__name__}: {str(e)[:120]}'
    _BACKENDS = out
    return list(out)


def backend_status():
    backends()
    return dict(_STATUS)


def _solver(backend, t):
    t = max(2, int(t))
    if backend == 'highs':
        return pulp.HiGHS(msg=False, timeLimit=t)
    return pulp.PULP_CBC_CMD(msg=False, timeLimit=t)


def _solve(prob, backend, t, p):
    """v3.6.1: розв’язання з ліміту в секундах + облік у замірах. PuLP/HiGHS/CBC не мають детермінованого ліміту,
    тому у відтворюваному режимі виклик, що дійшов до ліміту часу, позначається як «запобіжник реального часу»
    (результат такого виклику може залежати від швидкості ПК) — видно на листі «Час етапів» і у вікні."""
    import time as _t
    t0 = _t.perf_counter()
    prob.solve(_solver(backend, t))
    wall = _t.perf_counter() - t0
    hit = wall >= max(2, int(t)) * 0.95
    _timing.milp_call(bool(p.get('_Det')) and hit, hit, wall)


def components(parts, p):
    """Connected components of the pairwise-compatibility graph."""
    from engine.processor import compatible
    n = len(parts)
    adj = [[j for j in range(n) if j != i and compatible([parts[i], parts[j]], p)] for i in range(n)]
    seen, out = set(), []
    for i in range(n):
        if i in seen:
            continue
        stack, comp = [i], []
        seen.add(i)
        while stack:
            k = stack.pop()
            comp.append(k)
            for j in adj[k]:
                if j not in seen:
                    seen.add(j)
                    stack.append(j)
        out.append(sorted((parts[k] for k in comp), key=lambda x: x['No']))
    return sorted(out, key=lambda g: g[0]['No'])


def _status(prob):
    if prob.status == -1:                       # proved infeasible
        return 'infeasible'
    s = getattr(prob, 'sol_status', None)
    if s is None:
        s = 1 if pulp.LpStatus[prob.status] == 'Optimal' else 0
    return {1: 'optimal', 2: 'feasible', -1: 'infeasible'}.get(s, 'unknown')


def run_candidates(group, p, extra=()):
    from engine.processor import nominal_bounds, bracket_bounds
    P = p['PartsPerSheet']
    m = max(1, p['MinSheetsPerType'])
    top = max(m, min(max(nominal_bounds(x, p)[1] for x in group), max(x['RequiredQty'] for x in group)))   # v3.1.0
    R = {m} | {int(r) for r in extra}
    for x in group:
        lo, hi = nominal_bounds(x, p)
        for c in range(1, P + 1):
            R |= {math.ceil(lo / c), hi // c, math.ceil(x['RequiredQty'] / c)}
    R |= {b + 1 for b in bracket_bounds(p)}
    return sorted(r for r in R if m <= r <= top)


def solve_group(group, p, kmax, time_limit, mode=None, extra_runs=(), backend=None):
    """mode: None | ('advisor', 'over'|'under'). Returns dict(state, k, types, proven, dev, excess)."""
    from engine.processor import bounds, compatible, flow_key, part_cap, short_foil, NO, is_stock
    if pulp is None:
        return dict(state='unavailable', k=None, types=None, proven=False, dev={})
    bk = backend or (backends() or ['cbc'])[0]
    P, S = p['PartsPerSheet'], p['ShortSide']
    K = max(1, kmax)
    I = group
    R = run_candidates(I, p, extra_runs)
    if not R:
        return dict(state='infeasible', k=None, types=None, proven=False, dev={})
    fk = [flow_key(x, p) for x in I]                   # flow unit: foil element (strict) or material
    mats = sorted({k for k in fk if k})
    from engine.processor import fc_mode, FC_CLOSED
    strict = fc_mode(p) in FC_CLOSED
    prob = pulp.LpProblem('group', pulp.LpMinimize)
    u = {r: pulp.LpVariable(f'u{r}', 0, K, cat='Integer') for r in R}
    c, mem = {}, {}
    for i, x in enumerate(I):
        lo, hi = bounds(x, p)
        pc = part_cap(x, p)                            # «К-сть елементів тиснення фольгою» на один аркуш
        for r in R:
            ub = P * K if (mode and mode[0] == 'advisor') else min(P * K, hi // r, pc * K)
            if ub <= 0:
                continue
            c[i, r] = pulp.LpVariable(f'c{i}_{r}', 0, ub, cat='Integer')
            mem[i, r] = pulp.LpVariable(f'm{i}_{r}', cat='Binary')
            prob += c[i, r] <= ub * mem[i, r]
            prob += c[i, r] <= pc * u[r]
    prob += pulp.lpSum(u.values()) <= K
    for r in R:
        on = [i for i in range(len(I)) if (i, r) in c]
        prob += pulp.lpSum(c[i, r] for i in on) == P * u[r]
        for a_ in range(len(on)):
            for b_ in range(a_ + 1, len(on)):
                i, j = on[a_], on[b_]
                if not compatible([I[i], I[j]], p):
                    prob += mem[i, r] + mem[j, r] <= 1
        for side, key in ((0, 'Colors'), (1, 'BackColors')):        # ліміт фарб — окремо лице і зворот
            on_s = [i for i in on if side == 0 or I[i].get('HasBack')]
            cols = sorted({col for i in on_s for col in I[i].get(key) or ()})
            if len(cols) > p['MaxColorsPerSheet']:
                g = {col: pulp.LpVariable(f'g{side}_{r}_{k}', cat='Binary') for k, col in enumerate(cols)}
                for i in on_s:
                    for col in I[i].get(key) or ():
                        prob += g[col] >= mem[i, r]
                prob += pulp.lpSum(g.values()) <= p['MaxColorsPerSheet']
        fm = [mt for mt in mats if any(fk[i] == mt for i in on)]
        if fm:
            f = {mt: pulp.LpVariable(f'f{r}_{k}', 0, None, cat='Integer') for k, mt in enumerate(fm)}
            for mt in fm:
                pos = pulp.lpSum(c[i, r] for i in on if fk[i] == mt)
                prob += (pos == S * f[mt]) if strict and mt not in short_foil(p) else (pos <= S * f[mt])
            prob += pulp.lpSum(f.values()) <= p['FoilFlowLimit'] * u[r]
            prob += S * pulp.lpSum(f.values()) <= P * u[r]
            prob += (pulp.lpSum(c[i, r] for i in on if not I[i]['_Mat'])
                     >= S * pulp.lpSum(f.values()) - pulp.lpSum(c[i, r] for i in on if I[i]['_Mat']))
    lim = int(p.get('MaxTypesPerPart') or 0)
    if lim > 0:
        for i in range(len(I)):
            prob += pulp.lpSum(mem[i, r] for r in R if (i, r) in mem) <= lim
    printed = {i: pulp.lpSum(r * c[i, r] for r in R if (i, r) in c) for i in range(len(I))}
    dev_terms, over, under, dv = [], {}, {}, {}
    n_allow = p.get('TolPartsMax', 0)
    use_dev = n_allow < len(I)
    for i, x in enumerate(I):
        lo, hi = bounds(x, p)
        stk = is_stock(x, p)                           # v3.0.8: на склад — угору без обмеження, не в N
        if use_dev:                                    # не точно в кількість — лише N деталей
            dv[i] = pulp.LpVariable(f'dv{i}', cat='Binary')
            if not stk:
                prob += printed[i] - x['RequiredQty'] <= (hi + x['RequiredQty'] + 1) * dv[i]
            prob += x['RequiredQty'] - printed[i] <= (x['RequiredQty'] + 1) * dv[i]
        if mode and mode[0] == 'advisor':
            side = mode[1] if len(mode) > 1 else 'both'
            cap_ = x['RequiredQty'] // 2                  # concessions above 50 % of the order are not useful
            over[i] = pulp.LpVariable(f'o{i}', 0, cap_ if side != 'under' else 0)
            under[i] = pulp.LpVariable(f'd{i}', 0, min(cap_, max(0, lo - 1)) if side != 'over' else 0)
            if not stk:
                prob += printed[i] <= hi + over[i]
            prob += printed[i] >= lo - under[i]
            prob += printed[i] >= 1
            dev_terms.append((over[i] + under[i]) * (1000.0 / x['RequiredQty']))
        else:
            if not stk:
                prob += printed[i] <= hi
            prob += printed[i] >= lo
    e = pulp.LpVariable('excess', 0, len(I), cat='Integer')
    if dv:
        prob += e >= pulp.lpSum(dv.values()) - n_allow
    else:
        prob += e == 0
    if mode and mode[0] == 'advisor':
        prob += e == 0
        prob.setObjective(pulp.lpSum(dev_terms))
        _solve(prob, bk, time_limit, p)
        st = _status(prob)
        if st not in ('optimal', 'feasible'):
            return dict(state=st, k=None, types=None, proven=False, dev={}, excess=None)
        dev = {}
        for i, x in enumerate(I):
            o, d = math.ceil((over[i].varValue or 0) - 1e-6), math.ceil((under[i].varValue or 0) - 1e-6)
            if o > 0 or d > 0:
                dev[x['PartName']] = (o, d)
        adv_types = _limit_checked(_extract(I, R, u, c, p), p)
        if adv_types is None and lim > 0:
            return dict(state='unknown', k=None, types=None, proven=False, dev={}, excess=None)
        return dict(state=st, k=K, types=adv_types, proven=st == 'optimal', dev=dev, excess=0)
    prob.setObjective((K + 1) * e + pulp.lpSum(u.values()))     # спершу без «зайвих» деталей з допуском, потім типи
    _solve(prob, bk, time_limit * 0.6, p)
    st = _status(prob)
    if st not in ('optimal', 'feasible'):
        return dict(state=st, k=None, types=None, proven=st == 'infeasible', dev={}, excess=None)
    kstar = round(pulp.value(pulp.lpSum(u.values())))
    estar = round(e.varValue or 0)
    best = _limit_checked(_extract(I, R, u, c, p), p)
    prob += pulp.lpSum(u.values()) <= kstar
    prob += e <= estar
    prob.setObjective(pulp.lpSum(r * u[r] for r in R))
    _solve(prob, bk, time_limit * 0.4, p)
    if _status(prob) in ('optimal', 'feasible'):
        best = _limit_checked(_extract(I, R, u, c, p), p) or best
    if best is None and lim > 0:                # розкладка порушує «Максимум типів для однієї деталі» — не прийнято
        return dict(state='unknown', k=kstar, types=None, proven=False, dev={}, excess=None)
    dev = {x['PartName']: 1 for i, x in enumerate(I) if i in dv and (dv[i].varValue or 0) > 0.5}
    return dict(state=st, k=kstar, types=best, proven=st == 'optimal', dev=dev, excess=estar)


def _limit_checked(types, p):
    """None, if a part stands on more sheet types than «MaxTypesPerPart» allows (v3.0.6)."""
    from engine.processor import types_limit_ok
    return types if types is not None and types_limit_ok(types, p) else None


def _split(counts, by, n_sheets, p):
    """Split the positions of one run group into n_sheets sheets: foil in whole flows (chunks of ShortSide)."""
    from engine.processor import flow_key
    P, S, lim = p['PartsPerSheet'], p['ShortSide'], min(p['FoilFlowLimit'], p['LongSide'])
    chunks, plain = [], []
    for name in sorted(counts, key=lambda n: (flow_key(by[n], p) or '', by[n]['No'])):
        (plain if flow_key(by[name], p) is None else chunks).extend([name] * counts[name])
    foil_by_mat = {}
    for name in chunks:
        foil_by_mat.setdefault(flow_key(by[name], p), []).append(name)
    blocks = [lst[i:i + S] for lst in foil_by_mat.values() for i in range(0, len(lst), S)]
    blocks.sort(key=len, reverse=True)
    sheets = [{'flows': 0, 'pos': []} for _ in range(n_sheets)]
    for bl in blocks:
        cand = [sh for sh in sheets if sh['flows'] < lim and len(sh['pos']) + len(bl) <= P]
        if not cand:
            return None
        sh = min(cand, key=lambda s_: (s_['flows'], len(s_['pos'])))
        sh['flows'] += 1
        sh['pos'] += bl
    for sh in sheets:
        need = P - len(sh['pos'])
        sh['pos'] += plain[:need]
        plain = plain[need:]
        if len(sh['pos']) != P:
            return None
    return [dict(Counter(sh['pos'])) for sh in sheets] if not plain else None


def _extract(I, R, u, c, p):
    from engine.processor import layout
    by = {x['PartName']: x for x in I}
    types = []
    for r in R:
        k = round(u[r].varValue or 0)
        if k <= 0:
            continue
        counts = {}
        for i, x in enumerate(I):
            if (i, r) in c:
                cnt = round(c[i, r].varValue or 0)
                if cnt:
                    counts[x['PartName']] = cnt
        sheets = _split(counts, by, k, p)
        if sheets is None:
            return None
        for sc in sheets:
            st = layout(sc, [by[n] for n in sc], p)
            if st is None:
                return None
            st['NumSheets'] = r
            types.append(st)
    return types

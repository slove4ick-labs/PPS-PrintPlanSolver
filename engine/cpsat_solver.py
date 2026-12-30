"""OR-Tools CP-SAT model of one group of compatible parts (offline, Apache 2.0).

Unlike the MILP model (exact_solver), the print run of a sheet type is a free integer variable,
so «infeasible with K types» is a GLOBAL proof, not a proof among candidate runs.

Slot k (= one sheet type):  y_k ∈ {0,1};  n_k ∈ [MinSheets·y_k, U·y_k]  (good sheets)
  c_ik ∈ [0, Positions]  positions of part i;  m_ik ∈ {0,1} part present;  Σ_i c_ik = Positions·y_k
  z_ik = c_ik · n_k  (exact multiplication)   →   printed_i = Σ_k z_ik ∈ [lower_i, upper_i]
  pairwise-incompatible parts never on one slot;  Σ_k m_ik ≤ MaxTypesPerPart (v3.0.6, if > 0); distinct colours on a slot ≤ MaxColors (face and back separately);
  c_ik ≤ «К-сть елементів тиснення фольгою» of the part;
  tolerance: v_i ∈ {0,1}; v_i = 0 → printed_i = RequiredQty exactly; e ≥ Σ v_i − N (N = TolPartsMax, soft, e ≥ 0);
  foil: Σ c_ik (material m) ≤ ShortSide·f_mk;  Σ_m f_mk ≤ foil-flow limit;  every flow can be filled
  makeready: colour group of the slot and run bracket → norm %;  100·mr_k ≥ norm·n_k
  symmetry: y_k ≥ y_{k+1}, n_k ≥ n_{k+1}
Phase A: min (W·e + Σ y) — first no excess deviating parts, then fewer types.
Phase B: e ≤ e*, Σ y ≤ k*, min (deviating parts, then issued sheets) — v3.3.0 canonical hierarchy.  exact_k (price table): Σ y = K and e = 0.
"""
from engine import timing as _timing      # v3.6.0: заміри часу (без впливу на розрахунок)

_IMPORT_ERROR = ''
try:                                    # static import, optional dependency
    from ortools.sat.python import cp_model
except ImportError as _e:               # pragma: no cover - depends on installation
    cp_model = None
    _IMPORT_ERROR = f'{type(_e).__name__}: {_e}'[:200]


def import_error():
    return _IMPORT_ERROR


def available():
    return cp_model is not None


def _norm_intervals(p, U):
    """[(lo, hi, {group: norm_pct})] covering 1..U; the norm of every colour group is constant inside an interval."""
    from engine.processor import norm_pct
    table = p.get('_Norms')
    if not table or p['UseMakereadyNorms'] != 'Так':
        return None, []
    groups = sorted(table)
    cuts = sorted({u for g in groups for steps in table[g].values() for u, _ in steps if u < U})
    edges, lo = [], 1
    for c in cuts + [U]:
        if c >= lo:
            edges.append((lo, c))
            lo = c + 1
    return groups, [(a, b, {g: norm_pct(g, a, p)[0] for g in groups}) for a, b in edges]


def _extract(solver, I, y, n, c, p):
    from engine.processor import layout
    by = {x['PartName']: x for x in I}
    types = []
    for k in range(len(y)):
        if not solver.Value(y[k]):
            continue
        counts = {x['PartName']: solver.Value(c[i, k]) for i, x in enumerate(I) if solver.Value(c[i, k])}
        st = layout(counts, [by[nm] for nm in counts], p)
        if st is None:
            return None
        st['NumSheets'] = solver.Value(n[k])
        types.append(st)
    return types


def configure(solver, p, workers, time_limit):
    """v3.1.0: детермінований режим (p['_Det']) — однаковий вхід → однаковий результат на будь-якому ПК:
    фіксована кількість потоків (з налаштувань, не від ядер процесора), interleave_search (детерміноване чергування
    підрозв’язувачів), ліміт у детермінованому часі.
    v3.6.1: запобіжник реального часу (раніше — завжди ×10 ліміту) стандартно ВИМКНЕНО: на слабкому ПК він міг
    зупинити пошук раніше за детермінований ліміт, і результат залежав від швидкості ПК. Тепер слабкий ПК рахує
    довше, але так само. settings.json → solver → det_wall_cap_sec > 0 — повернути запобіжник (с на один виклик;
    спрацювання видно на листі «Час етапів» і у вікні). Зупинити розрахунок завжди можна кнопкою «Скасувати»."""
    solver.parameters.num_search_workers = max(1, workers)
    solver.parameters.random_seed = 7
    if p.get('_Det'):
        solver.parameters.interleave_search = True
        solver.parameters.max_deterministic_time = max(1.0, time_limit)
        cap = float(p.get('_DetCap') or 0)
        solver.parameters.max_time_in_seconds = max(cap, time_limit) if cap > 0 else 1e9
    else:
        solver.parameters.max_time_in_seconds = max(2.0, time_limit)


def elapsed(solver, p):
    return solver.deterministic_time if p.get('_Det') else solver.wall_time


def solve_group(group, p, kmax, time_limit, mode=None, hint=None, workers=8, exact_k=False, b_limit=None,
                forbid=None, issued_cap=None, base_print=None, base_types=None, soft=None, blk=None):
    """mode: kept for interface compatibility (ignored).  hint: known types for a warm start.
    exact_k=True — use exactly kmax types with no excess deviators (price table).
    forbid — v3.1.0 (альтернативи): список множин пар деталей {frozenset((a, b))}; нова розкладка має відрізнятися від
    кожної хоча б однією парою «разом на аркуші». issued_cap — верхня межа аркушів (чисті + приладка).
    base_print / base_types — v3.2.0 (локальне доуточнення): тираж і кількість типів деталі на ЗАФІКСОВАНИХ типах аркушів;
    модель добудовує лише вільні типи, межі допуску і «Максимум типів для деталі» діють на суму.
    soft — v3.6.2 (порадник «що прибере тип»): 'over' / 'under' / 'both'. Межі допуску м’які: надлишок o_i ≤ q_i // 2
    (лише 'over' / 'both') і недодрук u_i ≤ min(q_i // 2, lo_i − 1) (лише 'under' / 'both'); не більше kmax типів;
    деталей не точно в кількість — не більше N (e = 0); мінімізується Σ (o_i + u_i) / q_i (відносні поступки, ціла
    вага round(10⁹ / q_i)). Та сама модель, що в MILP-пораднику (exact_solver, mode=('advisor', side)), але тираж типу
    вільний і ліміт — у детермінованому часі (відтворюваний режим). dev = {деталь: (o, u)} лише з поступками.
    blk — v3.6.4 («Що заважає»): максимум точкових перевірок. Для кожної деталі два припущення (assumption): «межа
    допуску вгору діє» і «деталь у групі». Один розв’язок з усіма припущеннями; якщо неможливо — CP-SAT повертає
    достатній набір припущень (SufficientAssumptionsForInfeasibility). Скасування припущення ПОЗА цим набором
    неможливість не знімає — доведено одним розв’язком; окремо перевіряються лише припущення з набору.
    Повертає dict(state, blockers={деталь: [вердикт «без ліміту вгору», вердикт «без деталі»]}, solves, core).
    Returns dict(state, k, types, proven, dev, excess, issued); state ∈ optimal / feasible / infeasible / unknown / unavailable."""
    from engine.processor import (bounds, nominal_bounds, compatible, flow_key, part_cap, short_foil, NO, is_stock,
                                  partial_ok)
    if cp_model is None:
        return dict(state='unavailable', k=None, types=None, proven=False, dev={}, excess=None, issued=None)
    I = group
    P, S = p['PartsPerSheet'], p['ShortSide']
    K = max(1, kmax)
    m = max(1, p['MinSheetsPerType'])
    bnd = {x['PartName']: bounds(x, p) for x in I}
    stock = [is_stock(x, p) for x in I]                 # v3.0.8: на склад — угору без обмеження
    # v3.1.0: тираж типу ніколи не вигідно робити більшим за max(мінімум, найбільше замовлення групи) — доведено:
    # деталь «точно в кількість» обмежує n ≤ q, а для решти зменшення n до max q зберігає нижні межі. Це тримає домен
    # малим навіть при допуску 999 999 999 %.
    U = max(m, max(x['RequiredQty'] for x in I))
    allow_empty = partial_ok(p)                         # v3.0.8: неповний залишковий аркуш — не більше одного слота
    face_cols = sorted({c for x in I for c in x['Colors']})
    back_cols = sorted({c for x in I if x.get('HasBack') for c in x.get('BackColors') or ()})
    fk = [flow_key(x, p) for x in I]                   # flow unit: foil element (strict) or material
    mats = sorted({k for k in fk if k})
    from engine.processor import fc_mode, FC_CLOSED
    strict = fc_mode(p) in FC_CLOSED
    short = short_foil(p)                               # v3.0.7: елементи, що не заповнюють потік
    n_allow = p.get('TolPartsMax', 0)
    use_dev = n_allow < len(I)
    groups, intervals = _norm_intervals(p, U)
    md = cp_model.CpModel()
    y = [md.NewBoolVar(f'y{k}') for k in range(K)]
    n = [md.NewIntVar(0, U, f'n{k}') for k in range(K)]
    c, mem, z, mrs = {}, {}, {}, []
    E = [md.NewIntVar(0, P - 1 if allow_empty else 0, f'e{k}') for k in range(K)]   # порожні позиції слота
    hasE = [md.NewBoolVar(f'he{k}') for k in range(K)] if allow_empty else []
    for k in range(len(hasE)):
        md.Add(E[k] == 0).OnlyEnforceIf(hasE[k].Not())
        md.AddImplication(hasE[k], y[k])
    if hasE:
        md.Add(sum(hasE) <= 1)
    for k in range(K):
        md.Add(n[k] >= m).OnlyEnforceIf(y[k])
        md.Add(n[k] == 0).OnlyEnforceIf(y[k].Not())
        if k + 1 < K:
            md.AddImplication(y[k + 1], y[k])
            md.Add(n[k] >= n[k + 1])
        for i, x in enumerate(I):
            hi_i = bnd[x['PartName']][1]
            c[i, k] = md.NewIntVar(0, part_cap(x, p), f'c{i}_{k}')
            mem[i, k] = md.NewBoolVar(f'm{i}_{k}')
            md.Add(c[i, k] >= 1).OnlyEnforceIf(mem[i, k])
            md.Add(c[i, k] == 0).OnlyEnforceIf(mem[i, k].Not())
            md.AddImplication(mem[i, k], y[k])
            z[i, k] = md.NewIntVar(0, part_cap(x, p) * U if (stock[i] or soft or blk) else min(hi_i, part_cap(x, p) * U),
                                   f'z{i}_{k}')
            md.AddMultiplicationEquality(z[i, k], [c[i, k], n[k]])
        md.Add(sum(c[i, k] for i in range(len(I))) + E[k] == P * y[k])
        md.Add(sum(c[i, k] for i in range(len(I))) >= y[k])
        for i in range(len(I)):
            for j in range(i + 1, len(I)):
                if not compatible([I[i], I[j]], p):
                    md.AddBoolOr([mem[i, k].Not(), mem[j, k].Not()])
        gsides = []
        for side, cols in ((0, face_cols), (1, back_cols)):
            if not cols or (len(cols) <= p['MaxColorsPerSheet'] and not intervals):
                continue
            g = {col: md.NewBoolVar(f'g{side}_{k}_{q}') for q, col in enumerate(cols)}
            for i, x in enumerate(I):
                if side == 1 and not x.get('HasBack'):
                    continue
                for col in (x['Colors'] if side == 0 else x.get('BackColors') or ()):
                    md.AddImplication(mem[i, k], g[col])
            md.Add(sum(g.values()) <= p['MaxColorsPerSheet'])
            gsides.append(g)
        if mats:
            f = {mt: md.NewIntVar(0, p['LongSide'], f'f{k}_{q}') for q, mt in enumerate(mats)}
            closed_gap = []
            for mt in mats:
                pos = sum(c[i, k] for i in range(len(I)) if fk[i] == mt)
                md.Add(pos <= S * f[mt])
                if strict and mt not in short:   # whole flows of ONE foil element (+ empty places, v3.0.8)
                    closed_gap.append(S * f[mt] - pos)
            if closed_gap:
                md.Add(sum(closed_gap) <= E[k])
            md.Add(sum(f.values()) <= p['FoilFlowLimit'])
            md.Add(S * sum(f.values()) <= P)
            foil_pos = sum(c[i, k] for i, x in enumerate(I) if x['_Mat'])
            plain_pos = sum(c[i, k] for i, x in enumerate(I) if not x['_Mat'])
            md.Add(plain_pos + E[k] >= S * sum(f.values()) - foil_pos)
        if intervals:
            cc = md.NewIntVar(0, max(len(face_cols), len(back_cols), 1), f'cc{k}')
            for g in gsides:                       # колірність аркуша = більша зі сторін
                md.Add(cc >= sum(g.values()))
            gb = [md.NewBoolVar(f'gr{k}_{q}') for q in range(len(groups))]
            md.Add(sum(gb) == 1).OnlyEnforceIf(y[k])
            md.Add(sum(gb) == 0).OnlyEnforceIf(y[k].Not())
            for q, thr in enumerate(groups):
                if q + 1 < len(groups):
                    md.Add(cc <= thr).OnlyEnforceIf(gb[q])
                if q > 0:
                    md.Add(cc >= groups[q - 1] + 1).OnlyEnforceIf(gb[q])
            ib = [md.NewBoolVar(f'iv{k}_{q}') for q in range(len(intervals))]
            md.Add(sum(ib) == 1).OnlyEnforceIf(y[k])
            md.Add(sum(ib) == 0).OnlyEnforceIf(y[k].Not())
            mr = md.NewIntVar(0, U, f'mr{k}')
            for q, (a, b, norms) in enumerate(intervals):
                md.Add(n[k] >= a).OnlyEnforceIf(ib[q])
                md.Add(n[k] <= b).OnlyEnforceIf(ib[q])
                for gq, thr in enumerate(groups):
                    md.Add(10000 * mr >= round(norms[thr] * 100) * n[k]).OnlyEnforceIf([ib[q], gb[gq]])
            mrs.append(mr)
    if p.get('_Cuts', True) and not (soft or blk or base_print):
        # v3.6.5: вторинні (implied) лінійні обмеження. Добуток z = c·n у CP-SAT має слабку лінійну релаксацію, тому
        # межа не росла і мінімум аркушів не доводився. Обидва обмеження ЛОГІЧНО СЛІДУЮТЬ з моделі (множину допустимих
        # планів не змінюють):
        # 1) на кожному слоті Σ_i z_ik = n_k · Σ_i c_ik = n_k · (P·y_k − E_k) ≤ P·n_k (рівність, якщо неповних аркушів
        #    немає: E_k = 0; при y_k = 0 обидві частини = 0);
        # 2) Σ_i printed_i ≤ P · Σ n_k і printed_i ≥ lo_i → P · Σ n_k ≥ Σ_i lo_i (ємність аркушів).
        for k in range(K):
            tot_ = sum(z[i, k] for i in range(len(I)))
            if allow_empty:
                md.Add(tot_ <= P * n[k])
            else:
                md.Add(tot_ == P * n[k])
        md.Add(P * sum(n) >= sum(bnd[x['PartName']][0] for x in I))
        # v3.6.6: ще два сімейства валідних нерівностей (логічно випливають з моделі; допустимі плани не змінюють):
        # 3) по кожній деталі: lo_i ≤ printed_i = Σ_k c_ik·n_k ≤ cap_i · Σ_k n_k  →  cap_i · Σ n_k ≥ lo_i
        #    (деталь з малим числом кліше вимагає багато аркушів сумарно — раніше межа була лише загальною);
        # 4) огинаючі МакКорміка добутку z_ik = c_ik·n_k, c_ik ∈ [0, cap_i], n_k ∈ [0, U]:
        #    z ≤ cap_i·n_k,  z ≤ U·c_ik,  z ≥ cap_i·n_k + U·c_ik − cap_i·U.
        #    Лінійна релаксація AddMultiplicationEquality у CP-SAT слабка — саме вони дають розв’язувачу межу для фази B.
        for i, x in enumerate(I):
            cp_ = part_cap(x, p)
            md.Add(cp_ * sum(n) >= bnd[x['PartName']][0])
            for k in range(K):
                md.Add(z[i, k] <= cp_ * n[k])
                md.Add(z[i, k] <= U * c[i, k])
                md.Add(z[i, k] >= cp_ * n[k] + U * c[i, k] - cp_ * U)
    lim = int(p.get('MaxTypesPerPart') or 0)          # v3.0.6: деталь не більше ніж на lim типах аркушів
    bp, bt = base_print or {}, base_types or {}
    if lim > 0:
        for i, x in enumerate(I):
            md.Add(sum(mem[i, k] for k in range(K)) <= max(0, lim - bt.get(x['PartName'], 0)))
    devs, concede, assum = [], [], []
    for i, x in enumerate(I):
        lo, hi = bnd[x['PartName']]
        pr = bp.get(x['PartName'], 0) + sum(z[i, k] for k in range(K))
        if blk:                                              # v3.6.4: «Що заважає» — припущення на деталь
            a_tol, a_in = md.NewBoolVar(f'at{i}'), md.NewBoolVar(f'ai{i}')
            assum.append((x['PartName'], a_tol, a_in))
            for k in range(K):
                md.Add(c[i, k] == 0).OnlyEnforceIf(a_in.Not())          # «без деталі»: жодної позиції
            md.AddBoolOr([mem[i, k] for k in range(K)]).OnlyEnforceIf(a_in)
            if not stock[i]:
                md.Add(pr <= hi).OnlyEnforceIf([a_in, a_tol])          # «без ліміту вгору» = як «на склад»
            md.Add(pr >= lo).OnlyEnforceIf(a_in)
            if use_dev:
                v = md.NewBoolVar(f'v{i}')
                md.Add(pr >= x['RequiredQty']).OnlyEnforceIf([v.Not(), a_in])
                if not stock[i]:
                    md.Add(pr <= x['RequiredQty']).OnlyEnforceIf([v.Not(), a_in, a_tol])
                md.AddImplication(a_in.Not(), v.Not())                 # відсутня деталь не витрачає N
                devs.append((x['PartName'], v))
            continue
        if not bp.get(x['PartName'], 0):
            md.AddBoolOr([mem[i, k] for k in range(K)])      # every part printed
        if soft:                                             # v3.6.2: порадник — м’які межі допуску
            q = x['RequiredQty']
            ov = md.NewIntVar(0, q // 2 if soft != 'under' else 0, f'o{i}')
            un = md.NewIntVar(0, min(q // 2, max(0, lo - 1)) if soft != 'over' else 0, f'u{i}')
            if not stock[i]:
                md.Add(pr <= hi + ov)
            md.Add(pr >= lo - un)
            md.Add(pr >= 1)
            concede.append((x['PartName'], ov, un, max(1, round(10 ** 9 / q))))
        else:
            if not stock[i]:
                md.Add(pr <= hi)
            md.Add(pr >= lo)
        if use_dev:
            v = md.NewBoolVar(f'v{i}')
            if stock[i]:                                       # на склад: надлишок не рахується в N
                md.Add(pr >= x['RequiredQty']).OnlyEnforceIf(v.Not())
            else:
                md.Add(pr == x['RequiredQty']).OnlyEnforceIf(v.Not())   # не точно в кількість — лише N деталей
            devs.append((x['PartName'], v))
    if forbid:                                          # v3.1.0: інша розкладка, ніж уже знайдені
        names = [x['PartName'] for x in I]
        tog = {}
        for a in range(len(I)):
            for b in range(a + 1, len(I)):
                if not compatible([I[a], I[b]], p):
                    continue
                t = md.NewBoolVar(f'tg{a}_{b}')
                ts = []
                for k in range(K):
                    tk = md.NewBoolVar(f'tk{a}_{b}_{k}')
                    md.AddImplication(tk, mem[a, k])
                    md.AddImplication(tk, mem[b, k])
                    md.AddBoolOr([mem[a, k].Not(), mem[b, k].Not(), tk])
                    md.AddImplication(tk, t)
                    ts.append(tk)
                md.AddBoolOr(ts + [t.Not()])
                tog[frozenset((names[a], names[b]))] = t
        for S in forbid:
            terms = [t.Not() if pr in S else t for pr, t in tog.items()]
            if not terms:
                return dict(state='infeasible', k=None, types=None, proven=True, dev={}, excess=None, issued=None)
            md.AddBoolOr(terms)
    e = md.NewIntVar(0, len(I), 'excess')
    if devs:
        md.Add(e >= sum(v for _, v in devs) - n_allow)
    else:
        md.Add(e == 0)
    if blk:
        md.Add(e == 0)
        return _blockers_core(md, assum, I, y, n, c, p, K, time_limit, workers, int(blk))
    if soft:                                            # v3.6.2: порадник — одна фаза, ≤ kmax типів, без «зайвих» деталей
        md.Add(e == 0)
        md.Minimize(sum(w * (ov + un) for _, ov, un, w in concede))
        solver = cp_model.CpSolver()
        configure(solver, p, workers, max(2.0, time_limit))
        st = solver.Solve(md)
        _timing.solver_call(solver.StatusName(st), solver)
        if st == cp_model.INFEASIBLE:
            return dict(state='infeasible', k=None, types=None, proven=True, dev={}, excess=None, issued=None)
        if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            return dict(state='unknown', k=None, types=None, proven=False, dev={}, excess=None, issued=None)
        types = _extract(solver, I, y, n, c, p)
        if types is None:
            return dict(state='unknown', k=None, types=None, proven=False, dev={}, excess=None, issued=None)
        # поступки — з ФАКТИЧНОГО тиражу, а не зі значень змінних: розв’язок за ліміт часу (не оптимум) може мати
        # «зайві» o / u, які нічого не змінюють (тираж і так у межах) — їх у пораду не включаємо
        from engine.processor import printed as _printed
        got = _printed(types)
        dev = {}
        for x in I:
            lo, hi = bnd[x['PartName']]
            pr_ = got[x['PartName']]
            o_, u_ = max(0, pr_ - hi), max(0, lo - pr_)
            if o_ or u_:
                dev[x['PartName']] = (o_, u_)
        return dict(state='optimal' if st == cp_model.OPTIMAL else 'feasible', k=len(types), types=types,
                    proven=st == cp_model.OPTIMAL, dev=dev, excess=0, issued=None)
    if hint:
        hint = sorted(hint, key=lambda t: -t['NumSheets'])     # v3.2.0: узгоджено з симетрією n_k ≥ n_k+1
        for k, st in enumerate(hint[:K]):
            md.AddHint(y[k], 1)
            md.AddHint(n[k], st['NumSheets'])
            for i, x in enumerate(I):
                md.AddHint(c[i, k], st['Counts'].get(x['PartName'], 0))
    solver = cp_model.CpSolver()
    issued = sum(n) + sum(mrs)
    if issued_cap is not None:
        md.Add(issued <= int(issued_cap))
    empties = sum(E)
    best_a, dev_a, estar = None, {}, 0
    if exact_k:
        md.Add(sum(y) == K)
        md.Add(e == 0)
        md.Add(empties == 0)
        kstar, proven = K, True
        tB = max(2.0, time_limit)
    else:
        configure(solver, p, workers, max(2.0, time_limit * 0.6))
        W = P * K + 1                                     # спершу «зайві» відхилення, потім типи, потім порожні позиції
        md.Minimize((K + 1) * W * e + W * sum(y) + empties)
        st_a = solver.Solve(md)
        _timing.solver_call(solver.StatusName(st_a), solver)          # v3.6.0: заміри
        if st_a == cp_model.INFEASIBLE:
            return dict(state='infeasible', k=None, types=None, proven=True, dev={}, excess=None, issued=None)
        if st_a not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            return dict(state='unknown', k=None, types=None, proven=False, dev={}, excess=None, issued=None)
        kstar = sum(solver.Value(v) for v in y)
        estar = solver.Value(e)
        proven = st_a == cp_model.OPTIMAL
        best_a = _extract(solver, I, y, n, c, p)
        dev_a = {nm: 1 for nm, v in devs if solver.Value(v)}
        md.ClearHints()
        for k in range(K):
            md.AddHint(y[k], solver.Value(y[k]))
            md.AddHint(n[k], solver.Value(n[k]))
            for i in range(len(I)):
                md.AddHint(c[i, k], solver.Value(c[i, k]))
        md.ClearObjective()
        md.Add(sum(y) <= kstar)
        md.Add(e <= estar)
        md.Add(empties <= sum(solver.Value(v) for v in E))   # неповний аркуш — лише в тому обсязі, що в фазі A
        tB = b_limit or max(2.0, time_limit - elapsed(solver, p))   # phase B: all remaining time (or a short limit)
    # v3.3.0: канонічна ієрархія — після типів і порожніх позицій спершу МЕНШЕ деталей з допуском (критерій 4),
    # потім аркуші з приладкою (критерій 5). Ваги лексикографічні: soft · (верхня межа аркушів + 1) + аркуші.
    soft = sum(v for _, v in devs) if devs else 0
    big = K * U * 2 + 1
    md.Minimize(big * soft + issued if devs else issued)
    configure(solver, p, workers, tB)
    st_b = solver.Solve(md)
    _timing.solver_call(solver.StatusName(st_b), solver)
    if st_b == cp_model.INFEASIBLE:
        return dict(state='infeasible', k=None, types=None, proven=True, dev={}, excess=None, issued=None)
    if st_b not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        if best_a:
            return dict(state='optimal' if proven else 'feasible', k=len(best_a), types=best_a, proven=proven,
                        dev=dev_a, excess=estar, issued=None, phase_b_optimal=False)
        return dict(state='unknown', k=kstar, types=None, proven=proven, dev={}, excess=None, issued=None)
    types = _extract(solver, I, y, n, c, p)
    if types is None:
        return dict(state='unknown', k=kstar, types=best_a, proven=proven, dev=dev_a, excess=estar, issued=None)
    dev = {nm: 1 for nm, v in devs if solver.Value(v)}
    # v3.6.7: діагностика фази B (лише звіт): ціль = big · деталей з допуском + аркуші з приладкою, межа CP-SAT, розрив
    obj_b, bnd_b = float(solver.ObjectiveValue()), float(solver.BestObjectiveBound())
    return dict(state='optimal' if proven else 'feasible', k=len(types), types=types, proven=proven, dev=dev,
                excess=solver.Value(e), issued=sum(solver.Value(v) for v in n) + sum(solver.Value(v) for v in mrs),
                phase_b_optimal=st_b == cp_model.OPTIMAL, phase_b_objective=obj_b, phase_b_bound=bnd_b,
                phase_b_gap_pct=max(0.0, obj_b - bnd_b) / max(1.0, abs(obj_b)) * 100)


def _blockers_core(md, assum, I, y, n, c, p, K, time_limit, workers, max_checks):
    """v3.6.4: «Що заважає» через ядро неможливості (див. solve_group, blk). Вердикти — тексти engine.pool."""
    from engine.pool import YES, NO, UNKNOWN
    from engine.processor import validate_type, types_limit_ok
    lits = [(name, j, lit) for name, a_tol, a_in in assum for j, lit in ((0, a_tol), (1, a_in))]
    out = {name: [UNKNOWN, UNKNOWN] for name, _, _ in assum}
    by = {x['PartName']: x for x in I}
    solves = 0

    def run(active, nw):
        nonlocal solves
        md.ClearAssumptions()
        md.AddAssumptions(active)
        sv = cp_model.CpSolver()
        configure(sv, p, nw, max(1.0, time_limit))
        if nw == 1:              # ядро: interleave_search повертає замість ядра ВСІ припущення; 1 потік і так детермінований
            sv.parameters.interleave_search = False
        st = sv.Solve(md)
        solves += 1
        _timing.solver_call(sv.StatusName(st), sv)
        return sv, st

    def plan_ok(sv):
        ts = _extract(sv, I, y, n, c, p)
        return bool(ts) and len(ts) <= K and all(validate_type(t, by, p) for t in ts) and types_limit_ok(ts, p)

    # ядро — одним потоком: із кількома потоками CP-SAT може повернути не мінімальний, а весь набір припущень
    sv, st = run([l for _, _, l in lits], 1)
    if st in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        v = YES if plan_ok(sv) else UNKNOWN
        return dict(state='feasible', blockers={nm: [v, v] for nm in out}, solves=solves, core=0)
    if st != cp_model.INFEASIBLE:
        return dict(state='unknown', blockers=None, solves=solves, core=None)
    core_idx = set(sv.SufficientAssumptionsForInfeasibility())
    core = [(nm, j, l) for nm, j, l in lits if l.Index() in core_idx]
    for nm, j, l in lits:
        if l.Index() not in core_idx:
            out[nm][j] = NO                              # ядро лишається — доведено
    # Припущення l не задається (а не l = хиба): для «деталь у групі» це рівнозначно — якщо план існує лише з
    # деталлю, то він існує і з усіма припущеннями, а це вже доведено неможливим. Тоді нове ядро не містить l, і
    # кожне ще не перевірене припущення поза новим ядром теж отримує «ні (доведено)» без окремого розрахунку.
    pending = list(core)
    checks = 0
    while pending and checks < max(0, max_checks):
        nm, j, l = pending.pop(0)
        active = [x for _, _, x in lits if x is not l]
        sv, st = run(active, 1)
        checks += 1
        if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE, cp_model.INFEASIBLE) and workers > 1:
            sv, st = run(active, workers)      # не встановлено одним потоком — повтор усіма потоками (як у 3.6.3)
        if st in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            out[nm][j] = YES if plan_ok(sv) else UNKNOWN
        elif st == cp_model.INFEASIBLE:
            out[nm][j] = NO
            c2 = set(sv.SufficientAssumptionsForInfeasibility())
            for t in [t for t in pending if t[2].Index() not in c2]:
                out[t[0]][t[1]] = NO
                pending.remove(t)
    md.ClearAssumptions()
    return dict(state='infeasible', blockers=out, solves=solves, core=len(core))

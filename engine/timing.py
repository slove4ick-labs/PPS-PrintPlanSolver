"""v3.6.0: заміри часу етапів розрахунку (без бізнес-логіки, без GUI, без мережі).

Таймер активується в run_processing (activate). Етапи вкладаються: `with stage('3 Точна модель'):`.
Кожен виклик CP-SAT повідомляє про себе (solver_call) — статистика додається до ВСІХ відкритих етапів.
Розрахунок не змінюється: заміри лише читають годинник (time.perf_counter / time.process_time).

Процеси-воркери «Варіантів» мають свій таймер (worker_start / worker_stats); батьківський процес додає їх
статистику до відкритих етапів (absorb). У послідовному режимі воркер працює в тому самому процесі — тоді власний
таймер не створюється, щоб час процесора не рахувався двічі.
"""
import time
from contextlib import contextmanager

_CURRENT = None

HEAD = ['Етап', 'Рівень', 'Старт, с', 'Тривалість, с', 'Час процесора, с', 'Процесор / тривалість',
        'Викликів CP-SAT', 'Викликів PuLP (HiGHS / CBC)', 'Ліміт часу вичерпано', 'Оптимум доведено', 'CP-SAT: детермінований час',
        'CP-SAT: реальний час, с', 'Секунд на одиницю детермінованого часу', 'Спрацював запобіжник реального часу',
        'Кількість', 'Примітка']


def _r(x, n=2):
    return round(float(x), n)


class Timer:
    def __init__(self, log=None):
        self.t0, self.c0 = time.perf_counter(), time.process_time()
        self.rows, self.stack, self.log = [], [], log
        self.total = dict(solver_calls=0, limit_hit=0, proven=0, det=0.0, solver_wall=0.0, wall_cap=0, milp_calls=0)

    @contextmanager
    def stage(self, name, count=None, note=''):
        row = dict(stage=name, level=len(self.stack), start=_r(time.perf_counter() - self.t0), wall=0.0, cpu=0.0,
                   solver_calls=0, limit_hit=0, proven=0, det=0.0, solver_wall=0.0, wall_cap=0, milp_calls=0, count=count,
                   note=note)
        self.rows.append(row)
        self.stack.append(row)
        w, c = time.perf_counter(), time.process_time()
        try:
            yield row
        finally:
            row['wall'] = _r(time.perf_counter() - w)
            row['cpu'] += _r(time.process_time() - c)
            self.stack.remove(row)
            if self.log:
                try:
                    self.log(f"Етап «{name}»: {row['wall']} с, процесор {row['cpu']} с, CP-SAT викликів "
                             f"{row['solver_calls']} (ліміт вичерпано {row['limit_hit']})")
                except Exception:
                    pass

    def _add(self, key, v):
        self.total[key] += v
        for row in self.stack:
            row[key] += v

    def solver_call(self, proven, limit_hit, wall, det, wall_cap=False):
        self._add('solver_calls', 1)
        self._add('wall_cap', int(bool(wall_cap)))
        self._add('limit_hit', int(bool(limit_hit)))
        self._add('proven', int(bool(proven)))
        self._add('det', float(det or 0))
        self._add('solver_wall', float(wall or 0))

    def absorb(self, stats):
        """Статистика процесу-воркера (час процесора і CP-SAT) — до відкритих етапів батьківського процесу."""
        if not stats:
            return
        for k in ('solver_calls', 'limit_hit', 'proven', 'det', 'solver_wall', 'wall_cap', 'milp_calls'):
            self._add(k, stats.get(k, 0))
        for row in self.stack:
            row['cpu'] += float(stats.get('cpu', 0))
            row['worker_wall'] = row.get('worker_wall', 0.0) + float(stats.get('wall', 0))

    def elapsed(self):
        return _r(time.perf_counter() - self.t0)

    def table(self):
        out = []
        for r in self.rows:
            ratio = _r(r['cpu'] / r['wall'], 2) if r['wall'] > 0 else ''
            spd = _r(r['solver_wall'] / r['det'], 3) if r['det'] > 0 else ''
            note = r['note']
            if r.get('worker_wall'):
                note = (note + '; ' if note else '') + f"сума часу процесів-воркерів {_r(r['worker_wall'])} с"
            out.append(['  ' * r['level'] + r['stage'], r['level'], r['start'], r['wall'], _r(r['cpu']), ratio,
                        r['solver_calls'], r['milp_calls'], r['limit_hit'], r['proven'], _r(r['det']), _r(r['solver_wall']), spd,
                        r['wall_cap'], '' if r['count'] is None else r['count'], note or ''])
        return out

    def top(self, n=3):
        """Найдовші етапи верхнього рівня: [(назва, секунд, частка %)]."""
        tot = max(1e-9, sum(r['wall'] for r in self.rows if r['level'] == 0))
        top = sorted((r for r in self.rows if r['level'] == 0), key=lambda r: -r['wall'])[:n]
        return [(r['stage'], r['wall'], round(100 * r['wall'] / tot)) for r in top]

    def to_json(self):
        return dict(elapsed=self.elapsed(), solver=dict(self.total), stages=[dict(r) for r in self.rows])


def activate(timer):
    global _CURRENT
    _CURRENT = timer
    return timer


def current():
    return _CURRENT


@contextmanager
def stage(name, count=None, note='', detail=True):
    """Етап поточного таймера. detail=False (короткі розрахунки «Варіантів») — рядок не створюється, але виклики
    CP-SAT і далі рахуються у відкритих етапах."""
    t = _CURRENT
    if t is None or not detail:
        yield {}
        return
    with t.stage(name, count, note) as row:
        yield row


def solver_call(status_name, solver):
    """Викликається після кожного CpSolver.Solve. status_name: OPTIMAL / FEASIBLE / INFEASIBLE / UNKNOWN / …"""
    t = _CURRENT
    if t is None:
        return
    try:
        wall, det = solver.wall_time, solver.deterministic_time
        prm = solver.parameters
        # відтворюваний режим: ліміт у детермінованому часі; якщо розв’язувач зупинив запобіжник РЕАЛЬНОГО часу
        # (max_time_in_seconds), результат залежить від швидкості ПК — це треба бачити
        dlim = float(getattr(prm, 'max_deterministic_time', float('inf')))
        cap = (dlim < 1e12 and det < dlim * 0.99
               and wall >= prm.max_time_in_seconds * 0.98 and status_name not in ('OPTIMAL', 'INFEASIBLE'))
    except Exception:
        wall, det, cap = 0.0, 0.0, False
    t.solver_call(status_name in ('OPTIMAL', 'INFEASIBLE'), status_name in ('FEASIBLE', 'UNKNOWN'), wall, det, cap)


def milp_call(wall_dependent, limit_hit, wall):
    """v3.6.1: виклик PuLP/HiGHS/CBC (порадник, запасний розв’язувач). У них немає детермінованого ліміту: якщо виклик
    у відтворюваному режимі дійшов до ліміту часу, результат може залежати від швидкості ПК — рахується як
    «запобіжник реального часу»."""
    t = _CURRENT
    if t is None:
        return
    t._add('milp_calls', 1)
    t._add('limit_hit', int(bool(limit_hit)))
    t._add('wall_cap', int(bool(wall_dependent)))


def worker_start():
    """Процес-воркер: власний таймер, лише якщо в цьому процесі таймера ще немає (spawn). Повертає таймер або None."""
    if _CURRENT is not None:
        return None
    return activate(Timer())


def worker_stats(timer):
    if timer is None:
        return None
    activate(None)
    d = dict(timer.total)
    d.update(wall=timer.elapsed(), cpu=_r(time.process_time() - timer.c0))
    return d

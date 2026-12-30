"""Автотести Print Plan Solver 3.0: компоненти + самоперевірка V01–V56 на демо-замовленні у форматі PrintParts.
Запуск: 06_run_tests.bat (або python tests/run_tests.py). Звіт: tests/last_test_report.txt. Код виходу 0 = усе OK.
Триває кілька хвилин (повний розрахунок демо-замовлення з варіантами)."""
from pathlib import Path
import sys, json, re, shutil, tempfile, hashlib, subprocess, os

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
os.chdir(ROOT)

from engine import processor as E, selfcheck, cpsat_solver, exact_solver   # OR-Tools first (inside processor)
from openpyxl import Workbook, load_workbook
from engine.processor import (run_processing, read_input, resolve_parameters, read_norms, norm_pct, pct, add_sheet,
                              ProcessingError, DEFAULTS)

S0 = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))
HDR = ['PartName', 'RequiredQty', 'Colors', 'Lacquer_VD', 'Lacquer_UF', 'Foil', 'Embossing', 'Debossing',
       'К-сть елементів тиснення фольгою', 'Code', 'PartTolPlusPct', 'PartTolMinusPct', 'Lacquer_VD2']
T = Path(tempfile.mkdtemp(prefix='pps_tests_'))
results = []


def _local_copy(src, sub='_inputs'):
    """v3.8.1: тести читають КОПІЮ вхідних файлів у %TEMP%, а не файл у папці OneDrive.
    Причина: OneDrive / Excel / антивірус тимчасово блокують файл → PermissionError [Errno 13] у випадкових тестах.
    Копіювання з повторами (до ~10 с); оригінал не змінюється."""
    import time as _t
    dst = T / sub / Path(src).name
    dst.parent.mkdir(parents=True, exist_ok=True)
    last = None
    for i in range(20):
        try:
            shutil.copy2(src, dst)
            return dst
        except PermissionError as e:
            last = e
            _t.sleep(0.5)
    raise last


INP = _local_copy(ROOT / 'input' / 'PrintParts_DEMO.xlsx')
NF = _local_copy(ROOT / 'templates' / 'makeready_norms.xlsx')


def _report_on_crash(kind, value, tb):
    """v3.2.1: якщо набір тестів аварійно зупинився — звіт tests/last_test_report.txt усе одно створюється."""
    import traceback as _tb
    lines = [f'Print Plan Solver {E.VERSION} — автотести ЗУПИНЕНО аварійно', f'Виконано перевірок: {len(results)}', '',
             ''.join(_tb.format_exception(kind, value, tb)), ''] + [' | '.join(map(str, r)) for r in results]
    try:
        (ROOT / 'tests' / 'last_test_report.txt').write_text('\n'.join(lines), encoding='utf-8')
    finally:
        sys.__excepthook__(kind, value, tb)


sys.excepthook = _report_on_crash


def st(params=None, fast=True, **kw):
    """Settings for a test: parameters ONLY from the program (v3.0) = DEFAULTS + overrides."""
    s = json.loads(json.dumps(S0))
    s['parameters'] = dict(DEFAULTS, **(params or {}))
    if fast:
        s.update(scenarios=False, export_pdf=False,
                 solver=dict(s.get('solver', {}), group_time_limit_sec=10, advisor_time_limit_sec=5, price_table=False))
    s.update(kw)
    # Без паралельних процесів у цьому файлі: 'spawn' повторно імпортує головний модуль, а цей скрипт не під __main__.
    # Паралельний режим перевіряє tests/parallel_check.py.
    s['solver'] = dict(s.get('solver', {}), scenario_processes=1, use_cache='Ні',   # кеш не переносить стан між тестами
                       calc_mode='Ручний', lns_time_sec=(s.get('solver', {}).get('lns_time_sec', 0)
                                                         if (kw.get('solver') or {}).get('lns_time_sec') else 0))
    if fast:                                    # v3.1.0: швидкі тести без альтернатив і «що заважає»
        s['solver'].update(alt_count=0, blockers_enabled='Ні')
    return s


S = st()


def ck(area, name, ok, detail=''):
    results.append((area, name, 'OK' if ok else 'ПОМИЛКА', str(detail)[:160]))


def safe(area, name, fn):
    try:
        ok, detail = fn()
    except Exception as e:
        ok, detail = False, f'{type(e).__name__}: {e}'
    ck(area, name, ok, detail)


def R(*a):
    return list(a) + [None] * (len(HDR) - len(a))


def fx(name, rows, hdr=HDR, sheet='Parts', extra_sheet=None):
    f = T / (name + '.xlsx')
    w = Workbook()
    w.remove(w.active)
    if extra_sheet:
        add_sheet(w, extra_sheet, ['Key', 'Value'], [['TolerancePlusPct', 99]])
    add_sheet(w, sheet, hdr, rows)
    w.save(f)
    return f


def fails(path, s=None, nf=NF):
    try:
        run_processing(str(path), str(nf), str(T / 'e'), s or S)
        return False, 'помилки не було'
    except ProcessingError as e:
        stt = {r[0]: r[1] for r in load_workbook(e.result_path)['Перевірка'].iter_rows(min_row=2, values_only=True)}
        return stt.get('Статус') == 'ПОМИЛКА', str(e)


def problems_of(result):
    return [r for r in load_workbook(result)['Проблеми'].iter_rows(min_row=2, values_only=True)]


def check_of(result):
    return {r[0]: r[1] for r in load_workbook(result)['Перевірка'].iter_rows(min_row=2, values_only=True)}


def summary_of(result):
    return {r[2]: r for r in load_workbook(result)['Підсумок по деталях'].iter_rows(min_row=2, values_only=True)}


def neg_msg(fn):
    try:
        fn()
        return False, 'помилки не було'
    except ValueError as e:
        return 'без мінуса' in str(e) or 'від’ємне' in str(e), str(e)


# ---------------- input data ----------------
for name, path, nf in [('Відсутній вхідний файл', T / 'nope.xlsx', NF), ('Відсутній файл норм', INP, T / 'none.xlsx'),
                       ('Порожній список деталей', fx('empty', []), NF),
                       ('Повтор назви деталі', fx('dup', [R('A', 100, 'Cyan'), R('A', 200, 'Cyan')]), NF),
                       ('Текст замість тиражу', fx('txt', [R('A', 'abc', 'Cyan')]), NF),
                       ('Дробовий тираж', fx('fr', [R('A', 1.5, 'Cyan')]), NF),
                       ('Від’ємний тираж', fx('neg', [R('A', -1, 'Cyan')]), NF),
                       ('Відсутня колонка RequiredQty', fx('nocol', [['A', 'Cyan', None, None, None]],
                                                          hdr=['PartName', 'Colors', 'Lacquer_VD', 'Lacquer_UF', 'Embossing']), NF),
                       ('Текст у «К-сть елементів тиснення фольгою»',
                        fx('fmtxt', [R('A', 100, 'Cyan', None, None, 'срібна', None, None, 'багато')]), NF)]:
    safe('Вхідні дані', name + ' → зрозуміла помилка, програма не падає', lambda p=path, n=nf: fails(p, nf=n))
safe('Вхідні дані', 'Повтор назви → помилка з номером рядка і порадою об’єднати', lambda: (
    (lambda r: ('об’єднайте' in r[1] and 'рядок 3' in r[1], r[1]))(fails(fx('dup2', [R('A', 100, 'Cyan'), R('A', 200, 'Cyan')])))))
safe('Вхідні дані', 'Тираж 0 → рядок пропускається з повідомленням', lambda: (
    (lambda r: (len(r[0]) == 1 and any('тираж = 0' in str(i[2]) for i in r[2]), r[2]))(
        read_input(fx('zero', [R('A', 100, 'Cyan'), R('Z', 0, 'Cyan')]), S))))
safe('Вхідні дані', 'Різне написання фарб → одна фарба + повідомлення', lambda: (
    (lambda r: (r[0][0]['Colors'] == r[0][1]['Colors'] and any('написанням' in str(i[2]) for i in r[2]), ''))(
        read_input(fx('sp', [R('A', 100, 'Cyan; 871 С'), R('B', 100, 'cyan;871  c')]), S))))
safe('Вхідні дані', 'Лист Parameters у файлі ігнорується (параметри лише з програми) + повідомлення', lambda: (
    (lambda r: (r[1]['TolerancePlusPct'] == 15 and any('Parameters' in str(i[2]) for i in r[2]), r[1]['TolerancePlusPct']))(
        read_input(fx('withpar', [R('A', 100, 'Cyan')], extra_sheet='Parameters'), S))))
safe('Вхідні дані', 'Лист не «Parts», але єдиний у файлі → береться він із повідомленням', lambda: (
    (lambda r: (len(r[0]) == 1 and any('єдиний лист' in str(i[2]) for i in r[2]), r[2]))(
        read_input(fx('sheet1', [R('A', 100, 'Cyan')], sheet='Аркуш1'), S))))
safe('Вхідні дані', 'Заголовки без урахування регістру й зайвих пробілів', lambda: (
    (lambda r: (r[0][0]['FoilMax'] == 5, r[0][0]['FoilMax']))(
        read_input(fx('hdr', [R('A', 100, 'Cyan', None, None, 'срібна', None, None, 5)],
                      hdr=[h.upper() if h == 'Colors' else (' ' + h.lower() + ' ' if h.startswith('К-сть') else h) for h in HDR]), S))))

# ---------------- v3.0: лице / зворот, CMYK, ВД в окремий прогін, Debossing, ліміт фольги ----------------
def sides():
    rows = [R('A', 100, 'CMYK; 326; 330; 871 + CMYK', 'ВД лак матовий + ВД лак глянцевий', 'Glossy + Matt'),
            R('B', 100, 'CMYK', 'ВД лак з друком + ВД лак в окремий прогін'),
            R('C', 100, 'CMYK; 1 + CMYK + 2', None)]
    parts, p, iss = read_input(fx('sides', rows), S)
    a, b, c = parts
    ok = (a['Colors'] == ('326', '330', '871', 'black', 'cyan', 'magenta', 'yellow') and a['BackColors'] == ('black', 'cyan', 'magenta', 'yellow')
          and a['Lacquer_VD'] == 'ВД лак матовий' and a['BackVD'] == 'ВД лак глянцевий' and a['Lacquer_UF'] == 'Glossy'
          and a['BackUF'] == 'Matt' and a['HasBack'] and b['Lacquer_VD'] == E.VD_SEPARATE and not b['HasBack']
          and c['BackColors'] == ('2', 'black', 'cyan', 'magenta', 'yellow') and any('Більше одного «+»' in str(i[2]) for i in iss))
    return ok, (a['Colors'], a['BackColors'], b['Lacquer_VD'], c['BackColors'])
safe('Лице / зворот', 'Розбір «лице + зворот», «CMYK» = 4 фарби, «ВД з друком + ВД в окремий прогін» = одне значення лиця', sides)

def vd_pass_columns_parse():
    hdr = ['PartName', 'RequiredQty', 'Colors', 'ВД лак 1-ий прогін', 'ВД-лак 2-ий прогін', 'Lacquer_UF']
    rows = [
        ['A', 100, None, 'ВД лак матовий + ВД лак глянцевий', 'ВД лак матовий + ВД лак глянцевий', None],
        ['B', 100, None, None, '+ ВД лак глянцевий', None],
    ]
    parts, _, _ = read_input(fx('vd_pass_parse', rows, hdr=hdr), S)
    a, b = parts
    ok = (a['Lacquer_VD'] == 'ВД лак матовий' and a['BackVD'] == 'ВД лак глянцевий'
          and a['Lacquer_VD2'] == 'ВД лак матовий' and a['BackVD2'] == 'ВД лак глянцевий'
          and b['Lacquer_VD'] is None and b['BackVD'] is None
          and b['Lacquer_VD2'] is None and b['BackVD2'] == 'ВД лак глянцевий'
          and b['HasBack'])
    return ok, [(x['Lacquer_VD'], x['BackVD'], x['Lacquer_VD2'], x['BackVD2'], x['HasBack']) for x in parts]
safe('Лак ВД', 'Дві колонки прогонів окремо розбирають лице/зворот, включно з лаком лише на звороті', vd_pass_columns_parse)


def mk(name, colors=('cyan',), back=(), vd='Лак', bvd=None, uf=None, buf=None, foil=None, emb=None, deb=None, fmax=None, no=1,
       vd2=None, bvd2=None):
    return dict(PartName=name, RequiredQty=1000, Colors=tuple(colors), BackColors=tuple(back), ColorLabels={},
                Lacquer_VD=vd, Lacquer_VD2=vd2, BackVD=bvd, BackVD2=bvd2, Lacquer_UF=uf, BackUF=buf,
                HasBack=bool(back or bvd or bvd2 or buf), Foil=foil,
                Embossing=emb, Debossing=deb, _FoilMax=fmax, FoilMax=fmax, Code=None, PartTolPlusPct=None,
                PartTolMinusPct=None, _Mat=('silver' if foil else None), No=no)


def side_rules():
    p_ = E.resolve_parameters({}, S)
    cm = ('black', 'cyan', 'magenta', 'yellow')
    a = mk('A', cm, back=cm)
    b = mk('B', cm)
    c = mk('C', cm, back=cm + ('186',))
    d = mk('D', cm, back=('186', '871', '1', '2', '3', '4', '5'))           # зворот 7 Pantone + CMYK у A = 11 фарб
    forb = E.with_overrides(p_, {'BackNoneMix': 'Заборонено'})
    res = (E.compatible([a, b], p_), E.compatible([a, b], forb),
           E.compatible([a, c], p_), E.compatible([a, d], p_))           # c: CMYK-зворот + CMYK/Pantone-зворот → правило CMYK/Pantone
    return res == (True, False, False, False), res
safe('Лице / зворот', 'Зі зворотом + без звороту: Дозволено (стандартно) / Заборонено; CMYK/Pantone і ліміт фарб — окремо на звороті',
     side_rules)

def vd_pass_rules():
    p_ = E.resolve_parameters({}, S)
    allow = E.with_overrides(p_, {'VDSeparateMix': 'Дозволено'})
    a = mk('A', vd='ВД лак матовий', vd2='ВД лак глянцевий')
    same = mk('same', vd='ВД лак матовий', vd2='ВД лак глянцевий')
    no_pass2 = mk('no-pass2', vd='ВД лак матовий')
    other_pass2 = mk('other-pass2', vd='ВД лак матовий', vd2='ВД лак матовий')
    other_pass1 = mk('other-pass1', vd='ВД лак глянцевий', vd2='ВД лак глянцевий')
    back_a = mk('back-a', vd='ВД лак матовий', vd2='ВД лак глянцевий',
                back=('black',), bvd='ВД лак матовий', bvd2='ВД лак глянцевий')
    back_b = mk('back-b', vd='ВД лак матовий', vd2='ВД лак глянцевий',
                back=('black',), bvd='ВД лак матовий')
    res = (
        E.compatible([a, same], p_),
        E.compatible([a, no_pass2], p_),
        E.compatible([a, no_pass2], allow),
        E.compatible([a, other_pass2], allow),
        E.compatible([a, other_pass1], allow),
        E.compatible([back_a, back_b], p_),
        E.compatible([back_a, back_b], allow),
    )
    return res == (True, False, True, False, False, False, True), res
safe('Лак ВД', 'Сумісність прогонів: перший лак і назви другого прогону; перемикач дозволяє лише змішування з відсутнім 2-м прогоном',
     vd_pass_rules)


def vd_sep():
    p_ = E.resolve_parameters({}, S)
    a, b, c = mk('A', vd=E.VD_SEPARATE), mk('B', vd='ВД лак матовий'), mk('C', vd=E.VD_SEPARATE)
    allow = E.with_overrides(p_, {'VDSeparateMix': 'Дозволено'})
    res = (E.compatible([a, c], p_), E.compatible([a, b], p_), E.compatible([a, b], allow), p_['VDSeparateMix'])
    return res == (True, False, True, 'Заборонено'), res
safe('Лак ВД', '«ВД з друком + ВД в окремий прогін»: стандартно лише з таким самим; Дозволено — з іншими лаками', vd_sep)


def deboss():
    p_ = E.resolve_parameters({}, S)
    a, b, n = mk('A', deb='Deboss'), mk('B', deb='Deboss 2'), mk('N')
    mix = E.with_overrides(p_, {'DebossMode': 'Разом із деталями без Debossing'})
    res = (E.compatible([a, a], p_), E.compatible([a, n], p_), E.compatible([a, n], mix), E.compatible([a, b], mix), p_['DebossMode'])
    return res == (True, False, True, False, 'Тільки однорідний аркуш'), res
safe('Debossing', '2 режими: однорідний (стандартно) / разом із деталями без; різні Debossing — ніколи', deboss)
def deb_parse():
    a, b = E.deboss_mode('1'), E.deboss_mode('разом із деталями без debossing')
    try:
        E.deboss_mode('може')
        err = False
    except ValueError:
        err = True
    return (a, b, err) == (E.DEB_SAME, E.DEB_MIX, True), (a, b, err)
safe('Debossing', 'DebossMode: «1» / «2» і неправильне значення → помилка', deb_parse)


def foilmax_parse():
    vals = [E.foil_max('10+10', 'x'), E.foil_max('1 + 6', 'x'), E.foil_max(8.2, 'x'), E.foil_max('0,6', 'x'), E.foil_max(None, 'x')]
    return vals == [20, 7, 8, None, None], vals
safe('Ліміт фольги', '«10+10» = 20, «1 + 6» = 7, 8.2 → 8; 0,6 і порожньо → без обмеження', foilmax_parse)


def foilmax_rules():
    rows = [R('F', 1000, 'Cyan', None, None, 'срібна', None, None, 21), R('N', 1000, 'Cyan', None, None, None, None, None, 27),
            R('Z', 1000, 'Cyan', None, None, 'срібна', None, None, 0.6)]
    parts, p_, iss = read_input(fx('fm', rows), S)
    f, n, z = parts
    x = mk('X', foil='срібна листок', fmax=6)
    y = mk('Y', foil='срібна листок')
    ok_cap = E.layout({'X': 6, 'Y': 15}, [x, y], p_) is not None and E.layout({'X': 9, 'Y': 12}, [x, y], p_) is None
    return (f['FoilMax'] == 21 and n['FoilMax'] is None and z['FoilMax'] is None and ok_cap
            and any('без обмеження' in str(i[2]) for i in iss)), (f['FoilMax'], n['FoilMax'], z['FoilMax'], ok_cap)
safe('Ліміт фольги', 'Для деталей без фольги колонка ігнорується; 0,6 → без обмеження + повідомлення; позицій не більше ліміту', foilmax_rules)


def foilmax_run():
    rows = [R('F1', 6000, 'Cyan', None, None, 'срібна листок', None, None, 6), R('F2', 15000, 'Cyan', None, None, 'срібна листок'),
            R('Z', 1000, 'Cyan', None, None, 'срібна листок', None, None, 0.6)]
    res = run_processing(str(fx('fmrun', rows)), str(NF), str(T / 'fmrun'), st({'MinSheetsPerType': 0, 'TolPartsMax': 10}))
    sc = {r[0]: r[2] for r in load_workbook(res)['Самоперевірка'].iter_rows(min_row=2, values_only=True)}
    pr = problems_of(res)
    ps = {r[2]: r[6] for r in load_workbook(res)['Підсумок по деталях'].iter_rows(min_row=2, values_only=True)}
    return (sc['V39'] == 'OK' and ps.get('Z', 0) > 0 and not any('неможливо' in str(r[2]) for r in pr)), (sc['V39'], ps.get('Z'))
safe('Ліміт фольги', 'Розрахунок з лімітом позицій: V39 OK; деталь з 0,6 (= без обмеження) розміщена', foilmax_run)

# ---------------- допуск для N деталей (1А) ----------------
def tol_n():
    rows = [R('A', 1000, 'Cyan'), R('B', 1000, 'Cyan'), R('C', 1000, 'Cyan')]
    parts, p_, _ = read_input(fx('toln', rows), S)
    ty = [{'Counts': {'A': 7, 'B': 7, 'C': 7}, 'NumSheets': 150, 'ColorCount': 1}]   # кожна 1050 — у допуску, не точно
    res = []
    for n in (0, 2, 3):
        q = E.with_overrides(p_, {'TolPartsMax': n})
        res.append(sorted(E.classify(ty, parts, q).values()))
    return res == [['hard'] * 3, ['hard', 'soft', 'soft'], ['soft'] * 3], res
safe('Допуск', 'Допуск діє лише для N деталей: N=0 → усі порушення; N=2 → одна понад ліміт; N=3 → усі в допуску', tol_n)


def tol_exact_run():
    rows = [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan'), R('C', 12000, 'Cyan')]       # 1+2+4 = 7 → ×3 = 21, n = 1000
    r = run_processing(str(fx('exact', rows)), str(NF), str(T / 'exact'), st({'TolPartsMax': 0, 'MinSheetsPerType': 0}))
    v, ps = check_of(r), summary_of(r)
    return (v['Статус'] == 'OK' and all(ps[n][6] == ps[n][3] for n in 'ABC') and v['Самоперевірка'].startswith('OK')), \
        (v['Статус'], [ps[n][6] for n in 'ABC'])
safe('Допуск', 'N = 0: точно в кількість, коли це можливо (3000 / 6000 / 12000 → статус OK)', tol_exact_run)


def tol_excess_run():
    rows = [R('A', 5000, 'Cyan'), R('B', 7000, 'Magenta'), R('C', 9000, 'Yellow')]       # окремі аркуші, 21 позиція → не точно
    r = run_processing(str(fx('excess', rows)), str(NF), str(T / 'excess'),
                       st({'TolPartsMax': 1, 'MinSheetsPerType': 0, 'CMYKPantoneMix': 'Заборонено', 'MaxColorsPerSheet': 1}))
    v, pr = check_of(r), problems_of(r)
    return (v['Статус'] == 'Є порушення' and any('понад 1 дет.' in str(x[2]) for x in pr) and v['Самоперевірка'].startswith('OK')), \
        (v['Статус'], v['Самоперевірка'])
safe('Допуск', 'Понад N деталей з допуском → «Є порушення» з причиною; самоперевірка OK (V31)', tol_excess_run)

# ---------------- parameters ----------------
safe('Параметри', 'Допуск: «15», «15%», «0,5», 1 → 15 / 15 / 0,5 / 1 %',
     lambda: ((pct('15', 'x'), pct('15%', 'x'), pct('0,5', 'x'), pct(1, 'x')) == (15, 15, 0.5, 1), ''))
safe('Параметри', 'Допуск понад 999 999 999 % → помилка', lambda: (fails(INP, st({'TolerancePlusPct': 1000000000}))[0], ''))
safe('Параметри', 'Неправильне значення перемикача → помилка', lambda: (fails(INP, st({'BackNoneMix': 'може'}))[0], ''))
safe('Параметри', 'Максимум фарб 8 (> 7) → помилка', lambda: (fails(INP, st({'MaxColorsPerSheet': 8}))[0], ''))
safe('Параметри', 'Стандартні значення нових параметрів', lambda: (
    (DEFAULTS['BackNoneMix'], DEFAULTS['VDSeparateMix'], DEFAULTS['DebossMode'], DEFAULTS['TolPartsMax'])
    == ('Дозволено', 'Заборонено', 'Тільки однорідний аркуш', 3), ''))
safe('Параметри', 'Немає «Режиму мінімум типів» і «Джерела параметрів»', lambda: (
    not any(k.startswith('MinTypes') for k in DEFAULTS) and 'parameter_source' not in E.default_settings()
    and 'parameters' not in E.default_settings()['sheets'], ''))
safe('Параметри', 'Старий settings.json з MinTypes* і parameter_source = excel → працює зі стандартами', lambda: (
    (lambda p_: (p_['TolPartsMax'] == 3 and p_['TolerancePlusPct'] == 7, p_['TolPartsMax']))(
        E.resolve_parameters({}, dict(S, parameter_source='excel',
                                      parameters=dict(TolerancePlusPct=7, MinTypesMode='Так', MinTypesMaxParts=9))))))

# ---------------- захист введення ----------------
safe('Захист введення', 'Допуск униз −5 → помилка «без мінуса»',
     lambda: neg_msg(lambda: E.check_gui_parameters(dict(DEFAULTS, ToleranceMinusPct=-5), S)))
safe('Захист введення', 'N деталей з допуском −1 → помилка «без мінуса»',
     lambda: neg_msg(lambda: E.check_gui_parameters(dict(DEFAULTS, TolPartsMax=-1), S)))
safe('Захист введення', 'Індивідуальний допуск деталі −3 → помилка «без мінуса»',
     lambda: neg_msg(lambda: read_input(fx('negp', [R('A', 100, 'Cyan', None, None, None, None, None, None, None, None, -3)]), S)))
safe('Захист введення', 'Тираж «10 000» (пробіл / NBSP) читається як 10000', lambda: (
    (lambda r: ([x['RequiredQty'] for x in r[0]] == [10000, 10000], r[0]))(
        read_input(fx('sp1', [R('A', '10 000', 'Cyan'), R('B', '10\u00a0000', 'Cyan')]), S))))
safe('Захист введення', 'Фарби через кому → окремі фарби + повідомлення', lambda: (
    (lambda r: (r[0][0]['Colors'] == ('cyan', 'magenta') and any('комою' in str(i[2]) for i in r[2]), r[0][0]['Colors']))(
        read_input(fx('comma', [R('A', 100, 'Cyan, Magenta')]), S))))
safe('Захист введення', 'Лак ВД з різним регістром/пробілами → один лак', lambda: (
    (lambda r: (E.compatible(r[0], r[1]) and any('ВД лак' in str(i[2]) for i in r[2]), r[2]))(
        read_input(fx('vd', [R('A', 100, 'Cyan', 'Лак матовий'), R('B', 100, 'Cyan', 'лак  МАТОВИЙ')]), S))))
safe('Захист введення', 'Нерозпізнаний матеріал фольги → попередження', lambda: (
    (lambda iss: (any('не розпізнано' in str(i[2]) for i in iss), iss))(
        read_input(fx('mat', [R('A', 100, 'Cyan', None, None, 'листок верх')]), S)[2])))
safe('Захист введення', 'Порожній тираж → «порожньо — введіть число»', lambda: (
    (lambda r: (r[0] and 'порожньо' in r[1], r[1]))(fails(fx('qn', [R('A', None, 'Cyan')])))))


def blank_out():
    try:
        run_processing(str(INP), str(NF), '', S)
        return False, 'помилки не було'
    except Exception as e:
        return 'папку результату' in str(e), str(e)
safe('Захист введення', 'Порожня папка результату → зрозуміла помилка', blank_out)

# ---------------- скасування (окремий процес) ----------------
def child_suite(script, area, timeout):
    """v3.2.1: дочірній тест-скрипт. На Windows консольне кодування підпроцесу — cp1251, тому вивід примусово UTF-8
    (PYTHONIOENCODING / PYTHONUTF8), а нечитні байти замінюються. Будь-яка помилка підпроцесу (таймаут, падіння,
    кодування) — рядок ПОМИЛКА у звіті, а не аварійне завершення всього набору тестів."""
    env = dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONUTF8='1')
    try:
        r = subprocess.run([sys.executable, str(ROOT / 'tests' / script), str(T / script[:4])], capture_output=True,
                           text=True, encoding='utf-8', errors='replace', timeout=timeout, env=env)
    except subprocess.TimeoutExpired as e:
        # v3.3.6: перевірки, що встигли завершитись, не губляться; у звіті — яка саме не встигла
        # вивід підпроцесу при таймауті не гарантований — дочірній скрипт дублює хід у progress.txt своєї папки
        pf = T / script[:4] / 'progress.txt'
        out = pf.read_text(encoding='utf-8', errors='replace') if pf.exists() else ''
        done = []
        for l in out.splitlines():
            if l.startswith('CASE '):
                try:
                    done.append(json.loads(l[5:]))
                except ValueError:
                    pass
        started = [l[6:].strip() for l in out.splitlines() if l.startswith('START ')]
        hung = started[-1] if started and len(started) > len(done) else 'невідомо'
        return done + [(area, f'{script}: не завершено за {timeout} с', False, f'зависла перевірка: {hung}'[:300])]
    except Exception as e:
        return [(area, f'{script} виконано', False, f'{type(e).__name__}: {e}'[:300])]
    out, err = r.stdout or '', r.stderr or ''
    line = [l for l in out.splitlines() if l.startswith('RESULT ')]
    if not line:
        return [(area, f'{script} виконано', False, (err or out or f'код виходу {r.returncode}')[-300:])]
    try:
        return json.loads(line[-1][7:])
    except ValueError as e:
        return [(area, f'{script}: результат не прочитано', False, str(e)[:300])]
for area, name, ok, det in child_suite('cancel_check.py', 'Скасування', 900):
    ck(area, name, ok, det)
# ---------------- будь-яка сітка (v3.0.1) ----------------
for area, name, ok, det in child_suite('grid_check.py', 'Будь-яка сітка', 1800):
    ck(area, name, ok, det)


def rule_text_dynamic():
    p_ = E.resolve_parameters({}, dict(S, parameters=dict(DEFAULTS, LongSide=9, ShortSide=4)))
    txt = ' '.join(r['plain_language'] for r in E.rules(p_, S))
    return ('9 × 4 = 36 позицій' in txt and '4 стовпці × 9 рядів' in txt and '9 стовпців × 4 ряди' in txt
            and 'не більше 8' in txt and '7 × 3' not in txt), txt[:120]
safe('Будь-яка сітка', 'Тексти правил підставляють фактичну сітку (9 × 4 = 36 позицій, 8 вставок)', rule_text_dynamic)
safe('Будь-яка сітка', 'Відмінювання: 1 стовпець, 3 стовпці, 5 стовпців, 21 ряд', lambda: (
    (E.grid_text(1, 21), E.grid_text(3, 2), E.grid_text(5, 11)) ==
    ('1 стовпець × 21 ряд', '3 стовпці × 2 ряди', '5 стовпців × 11 рядів'), E.grid_text(5, 11)))

src_gui = (ROOT / 'src' / 'main_gui.py').read_text(encoding='utf-8')
ck('Скасування', 'EXE: freeze_support() до важких імпортів; кнопка скасування; вихід під час розрахунку',
   src_gui.find('multiprocessing.freeze_support()') < src_gui.find('from PySide6') and 'Скасувати розрахунок' in src_gui
   and 'Скасувати його і вийти' in src_gui)


def gui_rules():
    import ast
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    ok = ('apply_source' not in fn and 'self.source' not in src_gui and 'sheet_parameters' not in src_gui
          and 'self.params_tabs.setEnabled(not running)' in fn.get('set_running', '')
          and 'self.set_running(True)' in fn.get('launch', '') and 'self.set_running(False)' in fn.get('on_finished', '')
          and "'Мінімум типів'" not in src_gui and "'TolPartsMax'" in src_gui)
    return ok, sorted(k for k in ('set_running', 'launch', 'on_finished') if k not in fn)
safe('Інтерфейс', 'Поля «Джерело параметрів» і «Лист з параметрами» прибрано; вкладки активні, блокуються лише під час розрахунку; '
     'допуск і N — в одній вкладці', gui_rules)


def gui_user_settings():
    import ast
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    static = ('Зберігати мої налаштування' in src_gui and 'Відновити налаштування за замовчуванням' in src_gui
              and 'self.remember_box.isChecked()' in fn.get('launch', '') and 'self.user_bar.setEnabled(not running)' in fn.get('set_running', '')
              and "'settings.json').write_text" not in src_gui)          # стандартний settings.json програма не перезаписує
    # _load_user — виконується без Qt: пріоритет моїх налаштувань, remember=false, пошкоджений файл, неправильні значення
    import textwrap, types as _t
    ns = dict(json=json, check_gui_parameters=E.check_gui_parameters, solver_config=E.solver_config)
    exec(textwrap.dedent(fn['_load_user']), ns)
    up = T / 'user_settings.json'
    obj = _t.SimpleNamespace(settings=json.loads(json.dumps(S0)), user_path=up, USER_KEYS=('parameters', 'solver', 'sheets', 'header_row', 'columns'))
    res = []
    for data, expect in [({'remember': True, 'parameters': dict(S0['parameters'], TolPartsMax=7)}, 7),
                         ({'remember': False, 'parameters': dict(S0['parameters'], TolPartsMax=7)}, S0['parameters']['TolPartsMax']),
                         ({'remember': True, 'parameters': dict(S0['parameters'], ToleranceMinusPct=-5)}, S0['parameters']['TolPartsMax'])]:
        up.write_text(json.dumps(data), encoding='utf-8')
        obj.settings = json.loads(json.dumps(S0))
        rem, warn = ns['_load_user'](obj)
        res.append((obj.settings['parameters']['TolPartsMax'] == expect, rem, bool(warn)))
    up.write_text('{зламано', encoding='utf-8')
    obj.settings = json.loads(json.dumps(S0))
    rem, warn = ns['_load_user'](obj)
    res.append((obj.settings['parameters'] == S0['parameters'], rem, bool(warn)))
    ok = static and res == [(True, True, False), (True, False, False), (True, True, True), (True, False, True)]
    return ok, (static, res)
safe('Інтерфейс', 'Мої налаштування: галочка і «Відновити за замовчуванням»; user_settings.json має пріоритет, remember=false — '
     'стандартні, пошкоджений / неправильний файл — стандартні з попередженням', gui_user_settings)

# ---------------- фольга в потоці, конгрев (v2.9.4) ----------------
def screenshot_column():
    p_ = E.resolve_parameters({}, S)
    a = mk('#12', foil='срібна листок верх', emb='зверху signature', no=1)
    b = mk('#13', foil='срібна листок верх малий зліва', emb='зверху справа café crème', no=2)
    c = mk('#15', foil='срібна листок знизу', emb='знизу signature', no=3)
    n = mk('plain', no=4)
    by = {x['PartName']: x for x in (a, b, c, n)}

    def valid(flows, q):
        t = {'Flows': flows, 'Counts': dict(E.Counter(x for fl in flows for x in fl))}
        E.derive(t, by, q)
        return E.validate_type(t, by, q)
    loose = E.with_overrides(p_, {'FoilClicheMix': 'Дозволено', 'EmbossMode': 'Будь-який мікс'})
    strict = E.with_overrides(p_, {'EmbossMode': 'Будь-який мікс', 'FoilClicheMix': E.FC_ONE})
    col4 = [['#12', '#13', '#13']] + [['plain'] * 3] * 6
    col5 = [['#13', '#13', '#15']] + [['plain'] * 3] * 6
    mixed_plain = [['#12', '#12', 'plain']] + [['plain'] * 3] * 6
    good = [['#12'] * 3, ['#12'] * 3, ['#13'] * 3] + [['plain'] * 3] * 4
    res = (valid(col4, loose), valid(col4, strict), valid(col5, strict), valid(mixed_plain, strict), valid(good, strict))
    return res == (True, False, False, False, True), res
safe('Фольга в потоці', 'Різні елементи фольги в стовпці — заборонено стандартно; фольга + без фольги — заборонено', screenshot_column)


def emb_modes():
    p_ = E.resolve_parameters({}, S)
    a, b, n = mk('A', emb='зверху café crème'), mk('B', emb='зверху signature'), mk('N')
    out = {}
    for m in E.EMB_MODES:
        q = E.with_overrides(p_, {'EmbossMode': m})
        out[m] = (E.compatible([a, a], q), E.compatible([a, n], q), E.compatible([a, b], q), E.compatible([n, n], q))
    exp = {E.EMB_SAME: (True, False, False, True), E.EMB_ONE: (True, True, False, True), E.EMB_ANY: (True, True, True, True)}
    return out == exp and DEFAULTS['EmbossMode'] == E.EMB_ANY, out
safe('Конгрев', '3 режими; стандартно — будь-який мікс (v3.0.10)', emb_modes)

# ---------------- norms ----------------
p = resolve_parameters({}, S)
p['_Norms'] = read_norms(NF)
safe('Норми', 'Крок «до 500 включно» / «від 501» (макс. серія)', lambda: (norm_pct(5, 500, p)[0] == 5 and norm_pct(5, 501, p)[0] == 2.8, ''))
safe('Норми', 'Групи колірності 6 і 7', lambda: (norm_pct(6, 1000, p)[1] == 6 and norm_pct(7, 4000, p)[1] == 7, ''))
safe('Норми', 'Колірність аркуша = більша зі сторін (лице 4, зворот 6 → 6)', lambda: (
    E.color_count([mk('A', ('cyan', 'magenta', 'yellow', 'black'), back=('cyan', 'magenta', 'yellow', 'black', '1', '2'))]) == 6, ''))

# ---------------- solvers ----------------
safe('Розв’язувачі', 'OR-Tools CP-SAT доступний', lambda: (cpsat_solver.available(), ''))
safe('Розв’язувачі', 'PuLP: хоча б один MILP-бекенд (HiGHS або CBC)', lambda: (bool(exact_solver.backends()), exact_solver.backends()))


def cpsat_exact():
    parts_, p_, _ = read_input(fx('cpx', [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan'), R('C', 12000, 'Cyan')]), st({'MinSheetsPerType': 0}))
    q = E.with_overrides(p_, {'TolPartsMax': 0})
    r = cpsat_solver.solve_group(parts_, q, 2, 20, None, None, 8)
    pr = E.printed(r['types'] or [])
    return r['excess'] == 0 and all(pr[x['PartName']] == x['RequiredQty'] for x in parts_), (r['state'], dict(pr))
safe('Розв’язувачі', 'CP-SAT: N = 0 — усі деталі точно в кількість', cpsat_exact)


def milp_exact():
    parts_, p_, _ = read_input(fx('mpx', [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan'), R('C', 12000, 'Cyan')]), st({'MinSheetsPerType': 0}))
    q = E.with_overrides(p_, {'TolPartsMax': 0})
    r = exact_solver.solve_group(parts_, q, 2, 15, None, backend=exact_solver.backends()[-1])
    pr = E.printed(r['types'] or [])
    return r['excess'] == 0 and all(pr[x['PartName']] == x['RequiredQty'] for x in parts_), (r['state'], dict(pr))
safe('Розв’язувачі', 'Запасний MILP (PuLP): N = 0 — усі деталі точно в кількість', milp_exact)

# ---------------- calculation ----------------
def tiny():
    res = run_processing(str(fx('tiny', [R('Small', 50, 'Cyan')])), str(NF), str(T / 't'), st({'MinSheetsPerType': 100, 'TolPartsMax': 5}))
    pr = problems_of(res)
    return summary_of(res)['Small'][6] > 0 and any('Мінімум типу 100 аркушів' in str(r[3]) for r in pr), pr
safe('Розрахунок', 'Деталь ніколи не 0 шт; причина «мінімум типу … > межі»', tiny)
safe('Розрахунок', 'Деталь з 8 фарбами → не розміщується, причина в колонці', lambda: (
    (lambda pr: (any('8 фарб' in str(r[3]) for r in pr), pr))(
        problems_of(run_processing(str(fx('c8b', [R('A', 100, 'C1;C2;C3;C4;C5;C6;C7;C8')])), str(NF), str(T / 'c8'), S)))))


def no_solver():
    r = run_processing(str(INP), str(NF), str(T / 'ns'), st(solver=dict(S['solver'], enabled=False)))
    v = check_of(r)
    sc = v['Самоперевірка']
    errs = set(sc.replace('ПОМИЛКА:', '').replace(' ', '').split(',')) if sc.startswith('ПОМИЛКА') else set()
    return errs <= {'V07'} and 'Евристика' in v['Метод розрахунку'], (v['Кількість типів аркушів'], sc)
safe('Розрахунок', 'Без точної моделі: евристика; самоперевірка OK, крім допуску (V07) — евристика не гарантує допуск '
     'на реальному замовленні', no_solver)

# ---------------- time limits ----------------
def limits_parse():
    c = E.solver_config(dict(S, solver=dict(S['solver'], group_time_limit_sec='45 с', scenario_time_limit_sec='7,5',
                                          scenario_phase_b_sec=3)))
    return c['group_time_limit_sec'] == 45 and c['scenario_time_limit_sec'] == 7.5, c
safe('Ліміти часу', 'Читаються «45 с», «7,5»', limits_parse)
for name, ov in [('текст', {'group_time_limit_sec': 'довго'}), ('0 с', {'advisor_time_limit_sec': 0}),
                 ('понад максимум', {'group_time_limit_sec': 99999}),
                 ('доуточнення > ліміту варіантів', {'scenario_time_limit_sec': 5, 'scenario_phase_b_sec': 10})]:
    safe('Ліміти часу', f'Неправильний ліміт ({name}) → зрозуміла помилка до розрахунку',
         lambda ov=ov: (lambda r: (r[0] and ('с' in r[1]), r[1]))(fails(INP, dict(S, solver=dict(S['solver'], **ov)))))

# ---------------- main: демо-замовлення ----------------
h = hashlib.sha256(INP.read_bytes()).hexdigest()
N_INP = len(read_input(INP, S)[0])          # кількість деталей демо-файла (input/PrintParts_DEMO.xlsx)
SM = st(fast=False)
SM['solver'] = dict(SM['solver'], group_time_limit_sec=15, scenario_time_limit_sec=6, scenario_phase_b_sec=2,
                    advisor_time_limit_sec=5, price_time_limit_sec=5, pair_scenarios=4, scenario_processes=1)
main = run_processing(str(INP), str(NF), str(T / 'main'), SM)
wb = load_workbook(main)
V = {r[0]: r[1] for r in wb['Перевірка'].iter_rows(min_row=2, values_only=True)}
SC = list(wb['Самоперевірка'].iter_rows(min_row=2, values_only=True))
for r in SC:
    ck('Самоперевірка демо', f'{r[0]} {r[1]}', r[2] == 'OK', r[3] or '')
ck('Результат демо', 'Вхідний файл не змінено', hashlib.sha256(INP.read_bytes()).hexdigest() == h)
ck('Результат демо', 'Самоперевірка V01–V56 (56 перевірок) OK', len(SC) == 56 and V.get('Самоперевірка') == 'OK (56/56)',
   V.get('Самоперевірка'))
ck('Результат демо', 'Метод: OR-Tools CP-SAT', 'CP-SAT' in str(V.get('Метод розрахунку')), V.get('Метод розрахунку'))
_PP, _QP, _ = read_input(INP, SM)
_UN = {x['PartName'] for x in _PP if E.short_unplaceable(x, _QP)}     # v3.0.9: «короткий» елемент без опцій — не розміщується
ck('Результат демо', f'Усі {N_INP} деталей розміщено, крім неможливих за правилами ({len(_UN)})', V.get('Оброблено деталей') == N_INP and
   all((r[6] > 0) != (r[2] in _UN) for r in wb['Підсумок по деталях'].iter_rows(min_row=2, values_only=True)), sorted(_UN))
ck('Результат демо', '«У допуску» не більше N = 3', V['Деталей з тиражем ≠ замовленому (у допуску)'] <= 3,
   V['Деталей з тиражем ≠ замовленому (у допуску)'])
ua = ['Типи аркушів', 'Схеми', 'Матриця розподілу', 'Підсумок по деталях', 'Перевірка', 'Резерв типів', 'Блокування груп',
      'Ціна типів', 'Варіанти розрахунку', 'Проблеми', 'Деталі', 'Правила', 'Самоперевірка']
ck('Результат демо', 'Листи результату українською', [n for n in wb.sheetnames if n in ua] == [n for n in ua if n in wb.sheetnames]
   and len(wb.sheetnames) >= 12, wb.sheetnames)
TY = list(wb['Типи аркушів'].iter_rows(min_row=1, values_only=True))
DEMO_PARTS = read_input(INP, S)[0]
HAS_BACK, HAS_DEB = any(x['HasBack'] for x in DEMO_PARTS), any(x['Debossing'] for x in DEMO_PARTS)
ck('Результат демо', '«Типи аркушів»: колонки «Зі зворотом» і «Debossing», фарби лице | зворот (якщо в демо є зворот)',
   'Зі зворотом: позицій' in TY[0] and 'Debossing: позицій' in TY[0]
   and (not HAS_BACK or any('зворот:' in str(r[TY[0].index('Фарби')]) for r in TY[1:])), (HAS_BACK, TY[0][-2:]))
SCH = ' '.join(str(c.value) for row in wb['Схеми'].iter_rows() for c in row if c.value)
# v3.3.5: лише клітинки схеми (#№…) — підпис над схемою з 3.3.3 сам містить «Зв: — фарби звороту»
SCH_CELLS = [str(c.value).split('\n')[1:] for row in wb['Схеми'].iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith('#') and '\n' in c.value]
_has = lambda pre: any(l.startswith(pre) for ln in SCH_CELLS for l in ln)
ck('Результат демо', 'Схеми: зворот («Зв:») і Debossing («Деб:») у клітинках (для деталей демо, що їх мають)',
   bool(SCH_CELLS) and _has('Зв: ') == HAS_BACK and _has('Деб: ') == HAS_DEB, (HAS_BACK, HAS_DEB, len(SCH_CELLS)))
VAR = list(wb['Варіанти розрахунку'].iter_rows(min_row=2, values_only=True))
ck('Результат демо', 'Варіанти: «Допуск для N деталей», Debossing, зворот', any('Допуск для' in str(r[1]) for r in VAR)
   and any('Debossing' in str(r[1]) for r in VAR) and any('зворот' in str(r[1]).lower() for r in VAR))
PRT = list(wb['Деталі'].iter_rows(min_row=1, values_only=True))
ck('Результат демо', '«Деталі»: зворот, Debossing і ліміт фольги окремими колонками',
   'Фарби (зворот)' in PRT[0] and 'Debossing' in PRT[0] and 'Макс. позицій на аркуші (фольга)' in PRT[0], PRT[0])
wb.close()

def types_layout():
    w = load_workbook(main, rich_text=True)
    ws_ = w['Типи аркушів']
    hd = [c.value for c in ws_[1]]
    i = hd.index('Деталі на аркуші (№ назва:позицій)')
    ok_cols = hd[:3] == ['Тип аркуша', 'Деталі на аркуші (№ назва:позицій)', 'Чистих аркушів'] \
        and hd[4:6] == ['Code:позицій', 'New Item number:позицій'] and ws_.freeze_panes == 'C2'
    red_ok = lines_ok = True
    for r in range(2, ws_.max_row + 1):
        for j in (i, hd.index('Code:позицій'), hd.index('New Item number:позицій')):
            v = ws_.cell(r, j + 1).value
            blocks = [] if isinstance(v, str) else [b for b in v if hasattr(b, 'font')]
            reds = [b.text for b in blocks if b.font is not None and str(getattr(b.font.color, 'rgb', '')).endswith('C00000')]
            if not reds or not all(t.startswith(':') for t in reds):
                red_ok = False
            if str(v).count('\n') + 1 != len(reds):
                lines_ok = False
    red2 = True
    for name in ('Лак ВД 1-ий прогін', 'Лак ВД 2-ий прогін', 'Фольга: типи', 'Конгрев: типи') + E.DETAIL_COLS:
        j = hd.index(name)
        for r in range(2, ws_.max_row + 1):
            v = ws_.cell(r, j + 1).value
            if v in (None, '—'):
                continue
            reds = [b.text for b in v if hasattr(b, 'font') and b.font is not None
                    and str(getattr(b.font.color, 'rgb', '')).endswith('C00000')] if not isinstance(v, str) else []
            if not reds or str(v).count('\n') + 1 != len(reds):
                red2 = False
            if name in E.DETAIL_COLS and not all(re.match(r'#\d\d:\d+$', x) for x in str(v).split('\n')):
                red2 = False
    hidden = [f'{x.title}!{k}' for x in w.worksheets for k, d in x.column_dimensions.items() if d.hidden]
    words = [f'{x.title}: {c.value}' for x in w.worksheets for c in x[1] if c.value and ('Видати' in str(c.value) or 'Приладка' in str(c.value))]
    sch = ' '.join(str(c.value) for row in w['Схеми'].iter_rows() for c in row if isinstance(c.value, str))
    ok = ok_cols and red_ok and lines_ok and red2 and not hidden and not words and 'видати' not in sch.lower()
    return ok, (ok_cols, red_ok, lines_ok, red2, hidden[:3], words[:3])
safe('Результат демо', 'v3.0.7 «Типи аркушів»: A — тип, B — деталі, закріплено A:B; «…: деталі» (ВД, УФ, фольга, конгрев, зворот, '
     'Debossing) — «#№:позицій» червоним; немає «Приладка» / «Видати» і прихованих колонок; схеми без «видати»', types_layout)


def mutation_v46():
    m = T / 'mut46.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Типи аркушів']
    hd = [c.value for c in ws_[1]]
    j = hd.index('Лак ВД 1-ий прогін') + 1
    r = next(r for r in range(2, ws_.max_row + 1) if ws_.cell(r, j).value not in (None, '—'))
    ws_.cell(r, j).value = 'ВД лак матовий:999'
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V46' in bad, bad
safe('Самоперевірка', 'V46 ловить неправильну кількість позицій лаку ВД', mutation_v46)


def clean_word():
    w = load_workbook(main)
    txt = ' '.join(c.value for ws_ in w.worksheets for row in ws_.iter_rows() for c in row if isinstance(c.value, str))
    return 'обрих аркушів' not in txt and 'Чистих аркушів' in txt and 'чистих аркушів' in txt, txt.count('Чистих аркушів')
safe('Результат демо', '«Добрих аркушів» замінено на «Чистих аркушів» у всьому результаті', clean_word)


def mutation_code():
    m = T / 'mutc.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Типи аркушів']
    hd = [c.value for c in ws_[1]]
    c = ws_.cell(2, hd.index('New Item number:позицій') + 1)
    c.value = 'X-999:1\n' + str(c.value)
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V41' in bad, bad
safe('Самоперевірка', 'V41 ловить невідповідність New Item number у «Типах аркушів»', mutation_code)


def scheme_codes():
    w = load_workbook(main)
    ws_ = w['Схеми']
    hdr = next(([c.value for c in r] for r in ws_.iter_rows() if any(c.value == 'New Item number' for c in r)), None)
    if not hdr:
        return False, 'немає колонок'
    i = hdr.index('Деталь')
    return hdr[i + 1:i + 3] == ['Code', 'New Item number'], hdr[i:i + 4]
safe('Результат демо', 'Схеми: колонки Code і New Item number одразу після «Деталь»', scheme_codes)


def mutation_scheme_code():
    m = T / 'muts.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Схеми']
    for r in ws_.iter_rows():
        vals = [c.value for c in r]
        if 'Code' in vals and 'New Item number' in vals:
            ci = vals.index('Code')
            hdr_row = r[0].row
            break
    ws_.cell(hdr_row + 1, ci + 1).value = 'X-000'
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V45' in bad, bad
safe('Самоперевірка', 'V45 ловить підмінений Code у легенді схеми', mutation_scheme_code)


def mutation():
    m = T / 'mut.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    w['Типи аркушів']['C2'] = w['Типи аркушів']['C2'].value - 1
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return bool(bad), bad
safe('Самоперевірка', 'Ловить навмисно внесену помилку (тираж типу −1)', mutation)


def mutation_hash():
    m = T / 'mut2.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Перевірка']
    for r in range(2, ws_.max_row + 1):
        if ws_.cell(r, 1).value == 'Контрольна сума вхідного файла (SHA-256)':
            ws_.cell(r, 2).value = '0' * 64
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM, input_hash=h) if c[2] != 'OK']
    return 'V35' in bad, bad
safe('Самоперевірка', 'V35 ловить підмінену контрольну суму входу', mutation_hash)


def v20_catches():
    rows = [R(f'S{i}', 3000, 'Cyan', 'Лак матовий', None, 'срібна листок верх') for i in range(3)] + \
           [R(f'N{i}', 3000, 'Cyan', 'Лак матовий') for i in range(4)]
    src = fx('v20', rows)
    s_ = st({'MinSheetsPerType': 0, 'TolPartsMax': 10, 'FoilClicheMix': E.FC_ONE})
    res = run_processing(str(src), str(NF), str(T / 'v20'), s_)
    m = T / 'v20mut.xlsx'
    shutil.copy(res, m)
    w = load_workbook(m)
    ws_ = w['Схеми']
    cells = [c for row in ws_.iter_rows(min_row=4, min_col=2, max_col=8) for c in row
             if isinstance(c.value, str) and c.value.startswith('#')]
    foil = next(c for c in cells if 'Ф: ' in c.value)
    plain = next(c for c in cells if 'Ф: ' not in c.value)
    foil.value = plain.value
    w.save(m)
    pp = resolve_parameters({}, s_)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(src), str(NF), pp, s_) if c[2] != 'OK']
    return 'V20' in bad, bad
safe('Самоперевірка', 'V20 ловить деталь без фольги в потоці з фольгою', v20_catches)

# ---------------- v3.0.5: «Варіанти розрахунку», перевірка входу, порівняння, застосування варіанта ----------------
from engine import variants as VV, precheck as PC, compare as CP


def variants_sheet():
    from openpyxl.utils import get_column_letter as gl
    w = load_workbook(main)
    ws_ = w['Варіанти розрахунку']
    hd = [c.value for c in ws_[1]]
    need = ['Різниця чистих аркушів', 'Мінімум доведено', 'Що змінилось', 'Оцінка']
    rows = [dict(zip(hd, r)) for r in ws_.iter_rows(min_row=2, values_only=True)]
    num = [r for r in rows if isinstance(r['Типів аркушів'], int)]
    diff_ok = all('видати' not in str(r['Різниця від основного']) for r in num)
    grades = {str(r['Оцінка']) for r in num}
    search = [r for r in rows if str(r['Сценарій']).startswith('Пошук:')]
    pairs = [r for r in rows if str(r['Сценарій']).startswith('Пара:')]
    proven = all(r['Мінімум доведено'] in ('так', 'ні (може бути менше)') for r in num)
    gi = hd.index('Оцінка') + 1
    fills = [str(ws_.cell(i, 1).fill.fgColor.rgb) for i in range(2, ws_.max_row + 1)
             if str(ws_.cell(i, gi).value) == 'найкращий (Парето)']
    greys = [str(ws_.cell(i, 1).font.color.rgb if ws_.cell(i, 1).font.color else '') for i in range(2, ws_.max_row + 1)
             if str(ws_.cell(i, gi).value).startswith('гірший')]
    chart = w['Графік варіантів']
    ok = (all(h in hd for h in need) and diff_ok and 'найкращий (Парето)' in grades and len(search) == 3
          and 0 < len(pairs) <= 4 and proven and all(f.endswith('C6EFCE') for f in fills)
          and all(g.endswith('808080') for g in greys) and len(chart._charts) == 1 and chart.max_row == len(num) + 1)
    return ok, (diff_ok, sorted(grades)[:2], len(search), len(pairs), proven, len(chart._charts), chart.max_row, len(num))
safe('Варіанти', 'Нові колонки, Парето (зелений / сірий), 3 пошуки, пари ≤ ліміту, «Мінімум доведено», графік типи ↔ чисті аркуші',
     variants_sheet)


def variants_json_summary():
    vj = json.loads(Path(main).with_suffix('.variants.json').read_text(encoding='utf-8'))
    sm = json.loads(Path(main).with_suffix('.summary.json').read_text(encoding='utf-8'))
    tv = sm.get('top_variants')
    ok = (len(vj) > 30 and vj[0]['no'] == 1 and all(k in sm for k in ('good', 'violations', 'proven', 'top_variants'))
          and isinstance(tv, list) and len(tv) <= 3 and all(v['viol'] == 0 and v['grade'] == 'найкращий (Парето)' for v in tv)
          and len({(v['types'], v['good']) for v in tv}) == len(tv))
    return ok, (len(vj), [v['no'] for v in tv])
safe('Варіанти', '.variants.json і підсумок для вікна програми (топ-3 без порушень, без повторів)', variants_json_summary)


def pareto_unit():
    mk_ = lambda no, t, g, v: dict(no=no, s=dict(types=t, good=g, viol=v))
    rows = [mk_(1, 9, 100, 0), mk_(2, 8, 120, 0), mk_(3, 9, 130, 0), mk_(4, 7, 90, 2), mk_(5, 8, 120, 0), dict(no=6, s=None)]
    best, dom = VV.pareto_rows(rows)
    return best == {1, 2, 4, 5} and set(dom) == {3} and dom[3] in (1, 2), (sorted(best), dom)
safe('Варіанти', 'Парето: не домінований за (типи, чисті аркуші, порушення); однакові — обидва найкращі', pareto_unit)


def apply_ov():
    prm = dict(DEFAULTS)
    a = VV.apply_overrides(prm, {'TolPartsMax': 10, 'CMYKPantoneMix': 'Дозволено'}, S)
    errs = []
    for bad in ({'індивідуальний допуск': '#05 угору 58 %'}, {'ToleranceMinusPct': -5}, None):
        try:
            VV.apply_overrides(prm, bad, S)
        except ValueError as e:
            errs.append(str(e)[:30])
    return a['TolPartsMax'] == 10 and a['CMYKPantoneMix'] == 'Дозволено' and prm['TolPartsMax'] == 3 and len(errs) == 3, errs
safe('Варіанти', '«Застосувати варіант»: параметри перевіряє engine; порада з індивідуальним допуском і −5 % не застосовуються', apply_ov)


def mutation_v47():
    m = T / 'mut47.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Варіанти розрахунку']
    hd = [c.value for c in ws_[1]]
    gi = hd.index('Оцінка') + 1
    r = next(i for i in range(2, ws_.max_row + 1) if str(ws_.cell(i, gi).value).startswith('гірший'))
    ws_.cell(r, gi).value = 'найкращий (Парето)'
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V47' in bad, bad
safe('Самоперевірка', 'V47 ловить неправильну позначку Парето', mutation_v47)


def extra_limits():
    errs = []
    for ov in ({'scenario_processes': 17}, {'pair_scenarios': 'abc'}, {'search_enabled': 'може'}, {'scenario_processes': -1}):
        try:
            E.solver_config(dict(S, solver=dict(S['solver'], **ov)))
        except ValueError as e:
            errs.append(str(e)[:40])
    c = E.solver_config(dict(S, solver=dict(S['solver'], scenario_processes='4', pair_scenarios=0, search_enabled='ні')))
    return len(errs) == 4 and c['scenario_processes'] == 4 and c['search_enabled'] == 'Ні', errs
safe('Варіанти', 'Нові налаштування: процесів 0–16, пар 0–45, пошук Так/Ні — неправильні значення → помилка', extra_limits)

REAL = ROOT / 'tests' / 'fixtures' / 'PrintParts_20261014_144207.xlsx'


def precheck_real():
    r = PC.check_input(str(REAL), S)
    msgs = ' | '.join(x[3] for x in r['rows'])
    return (r['ok'] and r['warnings'] == 2 and '«НОВІ» не схоже на назву лаку' in msgs and '«30.06.26»' in msgs
            and 'Деталей: 5' in msgs), r['summary']
safe('Перевірка входу', 'Реальний файл: «НОВІ» в УФ-лаку і дата в назві фольги → попередження; файл можна рахувати', precheck_real)


def precheck_all_errors():
    rows = [R('A', 100, 'Cyan'), R('B', None, 'Cyan'), R('A', 200, 'Cyan'), R('C', 'abc', 'Cyan'),
            R('D', 100, 'C1;C2;C3;C4;C5;C6;C7;C8'), R('E', 100, 'Cyan', None, None, 'срібна', None, None, 'багато'),
            R('A', 50, 'Cyan')]
    r = PC.check_input(str(fx('pc', rows)), S)
    msgs = ' | '.join(str(x[3]) for x in r['rows'])
    return (not r['ok'] and r['errors'] == 5 and 'рядках 2, 4, 8' in msgs and 'Порожній тираж' in msgs and '8 фарб' in msgs
            and 'некоректне' in msgs), (r['errors'], msgs[:150])
safe('Перевірка входу', 'Усі помилки одразу: повтор назви (усі рядки), порожній / текстовий тираж, 8 фарб, текст у ліміті фольги',
     precheck_all_errors)
safe('Перевірка входу', 'Немає файла / неправильні параметри → помилка без падіння', lambda: (
    (lambda a, b: (not a['ok'] and not b['ok'] and 'не знайдено' in a['rows'][0][3]
                   and any('Параметри програми' in x[3] for x in b['rows']), ''))(
        PC.check_input(str(T / 'nope.xlsx'), S), PC.check_input(str(INP), st({'TolerancePlusPct': 1000000000})))))


def real_run():
    s_ = st({'MinSheetsPerType': 100})
    r = run_processing(str(REAL), str(NF), str(T / 'real'), s_)
    v = check_of(r)
    ps = summary_of(r)
    return (v['Самоперевірка'].startswith('OK') and len(ps) == 5 and all(x[6] > 0 for x in ps.values())), \
        (v['Кількість типів аркушів'], v['Самоперевірка'])
safe('Реальний файл', 'PrintParts_20261014_144207: 5 деталей розміщено, самоперевірка OK', real_run)


def compare_two():
    s2 = st({'TolPartsMax': 10})
    other = run_processing(str(INP), str(NF), str(T / 'cmp'), s2)
    path = CP.compare_results(main, other, str(T / 'cmpout'))
    w = load_workbook(path)
    det = list(w['Деталі'].iter_rows(min_row=2, values_only=True))
    lay = list(w['Розкладки'].iter_rows(min_row=2, values_only=True))
    errs = []
    for a, b in ((main, main), (main, str(INP))):
        try:
            CP.compare_results(a, b, str(T / 'cmpout'))
        except ValueError as e:
            errs.append(str(e)[:30])
    return (w.sheetnames == ['Як читати', 'Порівняння', 'Деталі', 'Розкладки'] and len(det) == N_INP
            and {r[5] for r in lay} <= {'лише в A', 'лише в B', 'однакова розкладка', 'та сама розкладка, інший тираж'}
            and len(errs) == 2), (len(det), len(lay), errs)
safe('Порівняння', 'Два результати → Compare_*.xlsx (показники, деталі, розкладки); той самий файл / не результат → помилка',
     compare_two)


def gui_v305():
    import ast, textwrap
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    static = (all(t in src_gui for t in ('Перевірити вхідний файл', 'Застосувати варіант…', 'Порівняти результати…'))
              and 'self.apply_btn.setEnabled(not running)' in fn.get('set_running', '')
              and 'apply_overrides(' in fn.get('apply_variant', '') and 'check_input(' in fn.get('check_file', '')
              and 'compare_results(' in fn.get('compare_files', '') and 'extra_fields' in fn.get('collect_settings', '')
              and 'self.summary_text(sm)' in fn.get('done', ''))
    ns = {}
    exec(textwrap.dedent(fn['summary_text']).replace('@staticmethod', ''), ns)
    txt = ns['summary_text'](json.loads(Path(main).with_suffix('.summary.json').read_text(encoding='utf-8')))
    return static and 'Типів аркушів:' in txt and ('Найкращі варіанти' in txt or 'не знайдено' in txt), txt[:120]
safe('Інтерфейс', 'Кнопки «Перевірити вхідний файл», «Застосувати варіант…», «Порівняти результати…»; підсумок у вікні', gui_v305)


for area, name, ok, det in child_suite('parallel_check.py', 'Паралельно', 1800):
    ck(area, name, ok, det)

# ---------------- v3.0.6: «Максимум типів аркушів для однієї деталі» ----------------
def mtp_parse():
    d = resolve_parameters({}, S)['MaxTypesPerPart']
    two = resolve_parameters({}, st({'MaxTypesPerPart': '2'}))['MaxTypesPerPart']
    errs = []
    for bad in (-1, 'abc', 1.5):
        try:
            E.check_gui_parameters(dict(DEFAULTS, MaxTypesPerPart=bad), S)
        except ValueError as e:
            errs.append(str(e)[:40])
    return d == 2 and two == 2 and len(errs) == 3, (d, two, errs)
safe('Типи на деталь', 'Параметр: стандартно 2 (v3.0.10), «2» → 2; −1 / текст / дріб → зрозуміла помилка', mtp_parse)


def _max_types(path):
    w = load_workbook(path, data_only=True)
    ws_ = w['Підсумок по деталях']
    i = [c.value for c in ws_[1]].index('Типів аркушів з деталлю')
    return max(r[i] for r in ws_.iter_rows(min_row=2, values_only=True))


def mtp_runs():
    out = {}
    for m in (0, 1, 2):
        r = run_processing(str(INP), str(NF), str(T / f'mtp{m}'),
                           st({'MaxTypesPerPart': m, 'TolPartsMax': 25, 'ToleranceMinusPct': 3,
                               'FoilClicheMix': 'Дозволено', 'EmbossMode': 'Будь-який мікс'}))
        v = check_of(r)
        out[m] = (_max_types(r), v['Кількість типів аркушів'], v['Самоперевірка'])
    ok = (out[1][0] == 1 and out[2][0] <= 2 and all(x[2].startswith('OK') for x in out.values())
          and out[1][1] >= out[0][1])
    return ok, out
safe('Типи на деталь', 'Демо (параметри користувача): межа 1 / 2 дотримана, самоперевірка OK; межа 1 не дає менше типів',
     mtp_runs)


def mtp_cpsat():
    parts_, p_, _ = read_input(fx('mtp_cp', [R('A', 30000, 'Cyan'), R('B', 7000, 'Cyan'), R('C', 3100, 'Cyan')]),
                               st({'MinSheetsPerType': 0, 'TolPartsMax': 0}))
    q = E.with_overrides(p_, {'MaxTypesPerPart': 1})
    r = cpsat_solver.solve_group(parts_, q, 4, 20, None, None, 8)
    return r['types'] is not None and E.types_limit_ok(r['types'], q), (r['state'], r['k'])
safe('Типи на деталь', 'CP-SAT: межа в моделі (1 → кожна деталь на одному типі)', mtp_cpsat)


def mtp_milp():
    parts_, p_, _ = read_input(INP, st())
    q = E.with_overrides(p_, {'MaxTypesPerPart': 1})
    comp = exact_solver.components(parts_, q)[0]
    r = exact_solver.solve_group(comp, q, 4, 10, None, backend=exact_solver.backends()[-1])
    return (r['types'] is None or E.types_limit_ok(r['types'], q)), (r['state'], r['k'])
safe('Типи на деталь', 'Запасний MILP: розкладка з порушенням межі не повертається', mtp_milp)


def mtp_heur():
    parts_, p_, _ = read_input(INP, S)
    q = E.with_overrides(p_, {'MaxTypesPerPart': 1})
    t, *_ = E.solve(parts_, q)
    return E.types_limit_ok(t, q), len(t)
safe('Типи на деталь', 'Евристика: кожна деталь рівно на одному типі аркуша', mtp_heur)


def mutation_v49():
    m = T / 'mut49.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Підсумок по деталях']
    j = [c.value for c in ws_[1]].index('Типів аркушів з деталлю') + 1
    ws_.cell(2, j).value = (ws_.cell(2, j).value or 0) + 5
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    pp1 = E.with_overrides(pp, {'MaxTypesPerPart': 1})
    bad1 = [c[0] for c in selfcheck.run(str(main), str(INP), str(NF), pp1, SM) if c[2] != 'OK']
    multi = _max_types(main) > 1
    return 'V49' in bad and (('V49' in bad1) == multi), (bad, bad1, multi)
safe('Самоперевірка', 'V49 ловить підмінену кількість типів деталі і перевищення межі', mutation_v49)


def mtp_outputs():
    w = load_workbook(main, data_only=True)
    names = [r[1] for r in w['Варіанти розрахунку'].iter_rows(min_row=2, values_only=True)]
    rules_txt = ' '.join(str(r[0]) for r in w['Правила'].iter_rows(min_row=2, values_only=True))
    chk = {r[0]: r[1] for r in w['Перевірка'].iter_rows(min_row=2, values_only=True)}
    ok = (any(str(n).startswith('Деталь не більше ніж на 1 типах') for n in names)
          and 'Кількість типів аркушів для однієї деталі' in rules_txt
          and E.PARAM_LABELS['MaxTypesPerPart'] in chk and 'Найбільше типів аркушів для однієї деталі (факт)' in chk
          and "'MaxTypesPerPart'" in src_gui.split('GROUPS = {')[1].split('}')[0])
    return ok, chk.get(E.PARAM_LABELS['MaxTypesPerPart'])
safe('Типи на деталь', 'Варіанти «Деталь не більше ніж на N типах», правило, «Перевірка»; поле у вкладці «Аркуш»', mtp_outputs)


# ---------------- v3.0.7: деталь з малою кількістю кліше фольги, вивід без «видати» ----------------
def short_foil_unit():
    """v3.0.9: виняток v3.0.7 прибрано — «короткий» елемент НЕ ділить потік з деталями без фольги."""
    p_ = E.resolve_parameters({}, st({'FoilClicheMix': E.FC_ONE}))
    a, n = mk('CL', foil='срібна НОВЕ', fmax=2, no=1), mk('N', no=2)
    p_['_ShortFoil'] = E.short_foil_elements([a], p_)
    mixed = E.layout({'CL': 2, 'N': 19}, [a, n], p_)                      # 2 НОВЕ + деталь без фольги у потоці
    part = E.layout({'CL': 2, 'N': 18}, [a, n], E.with_overrides(p_, {'AllowPartialSheet': 'Так'}))
    flow = next((fl for fl in (part or {}).get('Flows', []) if 'CL' in fl), [])
    un = (E.short_unplaceable(a, p_), E.short_unplaceable(a, E.with_overrides(p_, {'BuyFoilCliches': 'Так'})),
          E.short_unplaceable(a, E.with_overrides(p_, {'AllowPartialSheet': 'Так'})))
    ok = (mixed is None and part is not None and sorted(flow) == sorted(['CL', 'CL', E.EMPTY])
          and E.short_foil(p_) == frozenset() and un == (True, False, False) and not E.placeable(a, p_))
    return ok, (mixed is None, flow, un)
safe('Фольга в потоці', 'v3.0.9: «короткий» елемент (2 кліше < 3) не ділить потік з деталями без фольги; лише порожні позиції '
     '(неповний аркуш) або закупівля кліше; обидва «Ні» — не розміщується', short_foil_unit)


def _flows_mixed(path):
    """Незалежно з листа «Схеми»: стовпці, де різні елементи фольги або фольга + деталь без фольги."""
    w = load_workbook(path)
    ws_, cur, grid, bad = w['Схеми'], None, {}, []
    for row in ws_.iter_rows():
        v = row[1].value if len(row) > 1 else None
        if isinstance(v, str) and re.match(r'^T\d+ — ', v):
            cur = v.split(' — ')[0]
            grid[cur] = []
        elif cur and isinstance(v, str) and (v.startswith('#') or v.startswith('○')):
            cells = []
            for c in row[1:]:
                if not (isinstance(c.value, str) and (c.value.startswith('#') or c.value.startswith('○'))):
                    break
                cells.append(c.value)
            grid[cur].append(cells)
    for t, g in grid.items():
        for col in zip(*g):
            foils = {(c.split('Ф: ')[1].split('\n')[0] if 'Ф: ' in c else None) for c in col if c.startswith('#')}
            if len(foils) > 1 and foils - {None}:
                bad.append(t)
    return bad


def cl_user_case():
    """Замовлення і параметри користувача (скрін 23.10): FoilClicheMix = Заборонено. Обидві нові опції «Ні» → #07 не
    розміщується (причина), жодного змішаного потоку; «Неповний аркуш» = Так → #07 розміщено, потік #07 + порожня позиція."""
    base = {'FoilMaterialMix': 'Дозволено', 'FoilClicheMix': 'Заборонено', 'EmbossMode': 'Будь-який мікс',
            'TolPartsMax': 25, 'MaxTypesPerPart': 2}
    out = {}
    candidates = [part['PartName'] for part in DEMO_PARTS
                  if part['RequiredQty'] == 5600 and part.get('FoilMax') == 2
                  and 'НОВЕ' in str(part.get('Foil') or '').upper()]
    if len(candidates) != 1:
        return False, ('expected one short-foil demo detail', candidates)
    target_name = candidates[0]
    for case, ov in (('none', {}), ('part', {'AllowPartialSheet': 'Так'})):
        r = run_processing(str(INP), str(NF), str(T / ('cl' + case)), st(dict(base, **ov), solver=dict(S['solver'], group_time_limit_sec=20)))
        v, ps = check_of(r), summary_of(r)
        reason = any(target_name in str(x[1]) and 'Неповний залишковий аркуш' in str(x[3])
                     for x in problems_of(r))
        out[case] = (ps[target_name][6], v['Самоперевірка'], _flows_mixed(r), reason,
                     v.get('Порожніх позицій усього'))
    ok = (out['none'][0] == 0 and out['none'][3] and not out['none'][2] and out['none'][1].startswith('OK')
          and out['part'][0] >= 5600 and not out['part'][2] and out['part'][1].startswith('OK') and out['part'][4] >= 1)
    return ok, out
safe('Фольга в потоці', 'Замовлення користувача: без закупівлі і неповного аркуша #07 не розміщується (причина); з неповним — '
     'розміщено; змішаних потоків немає', cl_user_case)


def check_solvers_flag():
    r = subprocess.run([sys.executable, str(ROOT / 'src' / 'main_gui.py'), '--check-solvers'], capture_output=True, timeout=120,
                       env=dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONUTF8='1'))
    log = ROOT / 'logs' / 'solver_check.txt'
    txt = log.read_text(encoding='utf-8') if log.exists() else ''
    return r.returncode == 0 and 'cpsat=True' in txt and 'cbc' in txt, (r.returncode, txt[:120])
safe('Код', 'main_gui --check-solvers: CP-SAT доступний (цим ключем build_exe перевіряє зібраний EXE)', check_solvers_flag)


# ---------------- v3.0.8: закупівля кліше, неповний залишковий аркуш, деталі на склад ----------------
USER = {'FoilMaterialMix': 'Заборонено', 'FoilClicheMix': 'Заборонено', 'EmbossMode': 'Будь-який мікс', 'TolPartsMax': 25,
        'MaxTypesPerPart': 2}


def new_params():
    d = resolve_parameters({}, S)
    p2 = resolve_parameters({}, st({'BuyFoilCliches': 'так', 'AllowPartialSheet': 'Так', 'StockEnabled': 'Так',
                                    'StockParts': ['A', ' B ', '']}))
    errs = []
    for bad in ({'BuyFoilCliches': 'може'}, {'StockParts': 5}):
        try:
            E.check_gui_parameters(dict(DEFAULTS, **bad), S)
        except ValueError as e:
            errs.append(str(e)[:30])
    return ((d['BuyFoilCliches'], d['AllowPartialSheet'], d['StockEnabled'], d['StockParts']) == ('Ні', 'Ні', 'Ні', frozenset())
            and p2['BuyFoilCliches'] == 'Так' and p2['StockParts'] == frozenset({'A', 'B'}) and len(errs) == 2), (p2['StockParts'], errs)
safe('v3.0.8', 'Нові параметри: стандартно Ні / порожній перелік; «так» → Так; неправильні значення → помилка', new_params)


def buy_unit():
    p_ = E.resolve_parameters({}, S)
    x = mk('X', foil='срібна НОВЕ', fmax=2)
    q = E.with_overrides(p_, {'BuyFoilCliches': 'Так'})
    p_['_ShortFoil'] = q['_ShortFoil'] = E.short_foil_elements([x], p_)
    return (E.part_cap(x, p_) == 2 and E.part_cap(x, q) == 21 and E.short_foil(p_) == E.short_foil(q) == frozenset()), \
        (E.part_cap(x, p_), E.part_cap(x, q))
safe('v3.0.8', 'Закупівля кліше: Ні — ліміт з колонки; Так — ліміт не діє', buy_unit)


def buy_run():
    r = run_processing(str(INP), str(NF), str(T / 'buy'), st(dict(USER, BuyFoilCliches='Так')))
    v = check_of(r)
    w = load_workbook(r, data_only=True)
    ws_ = w['Підсумок по деталях']
    hd = [c.value for c in ws_[1]]
    rows = [dict(zip(hd, x)) for x in ws_.iter_rows(min_row=2, values_only=True)]
    over = [x for x in rows if isinstance(x['Докупити кліше'], int) and x['Докупити кліше'] > 0]
    return v['Самоперевірка'].startswith('OK') and v['Докупити кліше фольги усього, шт'] == sum(
        x['Докупити кліше'] for x in over), (v['Кількість типів аркушів'], v['Докупити кліше фольги усього, шт'], v['Самоперевірка'])
safe('v3.0.8', 'Закупівля кліше = Так (демо, параметри користувача): самоперевірка OK (V39, V52), «Докупити кліше» = сумі', buy_run)


def partial_unit():
    p_ = E.resolve_parameters({}, S)
    a = mk('CL', foil='срібна НОВЕ', fmax=2, no=1)
    q = E.with_overrides(p_, {'AllowPartialSheet': 'Так', 'FoilClicheMix': E.FC_ONE, '_ShortFoil': frozenset({'срібна НОВЕ'})})
    full = E.layout({'CL': 2}, [a], E.with_overrides(p_, {'FoilClicheMix': E.FC_ONE}))
    part = E.layout({'CL': 2}, [a], q)
    bt = E.build_type([a], q)[0]
    E._CACHE.clear()
    return (full is None and part is not None and part['Empty'] == 19 and bt is not None and bt['Empty'] == 19
            and E.printed([bt])['CL'] >= 1000), (part and part['Empty'], bt and bt['NumSheets'])
safe('v3.0.8', 'Неповний аркуш: деталь з 2 кліше — 2 позиції + 19 порожніх (лише якщо дозволено)', partial_unit)


def partial_cpsat():
    parts_, p_, _ = read_input(fx('pcp', [R('CL', 5600, 'Cyan', None, None, 'срібна НОВЕ', None, None, 2),
                                         R('B', 30000, 'Magenta')]),
                               st({'MinSheetsPerType': 0, 'TolPartsMax': 0, 'CMYKPantoneMix': 'Заборонено', 'MaxColorsPerSheet': 1}))
    no = cpsat_solver.solve_group([parts_[0]], p_, 2, 10, None, None, 8)
    q = E.with_overrides(p_, {'AllowPartialSheet': 'Так'})
    yes = cpsat_solver.solve_group([parts_[0]], q, 2, 10, None, None, 8)
    t = yes['types'] or []
    return (no['types'] is None and len(t) == 1 and t[0]['Empty'] == 19 and E.printed(t)['CL'] == 5600), \
        (no['state'], yes['state'], [x.get('Empty') for x in t])
safe('v3.0.8', 'CP-SAT: деталь з 2 кліше без партнерів — без неповного аркуша неможливо, з ним — 2800 × 2 = 5600 точно', partial_cpsat)


def partial_run():
    rows = [R('CL', 5600, 'Cyan', None, None, 'срібна НОВЕ', None, None, 2), R('B', 30000, 'Magenta')]
    src = fx('prun', rows)
    s_ = st({'MinSheetsPerType': 0, 'TolPartsMax': 0, 'CMYKPantoneMix': 'Заборонено', 'MaxColorsPerSheet': 1,
             'AllowPartialSheet': 'Так'}, export_pdf=True)
    r = run_processing(str(src), str(NF), str(T / 'prun'), s_)
    v, ps = check_of(r), summary_of(r)
    sch = ' '.join(str(c.value) for row in load_workbook(r)['Схеми'].iter_rows() for c in row if c.value)
    off = run_processing(str(src), str(NF), str(T / 'prun0'), dict(s_, parameters=dict(s_['parameters'], AllowPartialSheet='Ні')))
    v0, ps0 = check_of(off), summary_of(off)
    return (v['Самоперевірка'].startswith('OK') and ps['CL'][6] == 5600 and v['Порожніх позицій усього'] >= 1
            and 'порожня позиція' in sch and 'НЕПОВНИЙ' in sch and v0['Порожніх позицій усього'] == 0
            and ps0['CL'][6] == 0 and str(ps0['CL'][9]).startswith('Не розміщено')
            and v0['Самоперевірка'].startswith('OK')), (
                v['Самоперевірка'], ps['CL'][6], ps0['CL'][6], ps0['CL'][9], v0['Самоперевірка'])
safe('v3.0.8', 'Неповний аркуш: заборона не розміщує деталь, самоперевірка валідного результату OK', partial_run)


def partial_demo_same():
    r = run_processing(str(INP), str(NF), str(T / 'pdemo'), st(dict(USER, AllowPartialSheet='Так')))
    v = check_of(r)
    return v['Самоперевірка'].startswith('OK') and v['Кількість порушень'] == 0 and v['Кількість типів аркушів'] <= 8, \
        (v['Кількість типів аркушів'], v['Порожніх позицій усього'], v['Самоперевірка'])
safe('v3.0.8', 'Демо (параметри користувача) з дозволеним неповним аркушем: не гірше за 8 типів, порушень 0', partial_demo_same)


def stock_unit():
    p_ = E.resolve_parameters({}, st({'StockEnabled': 'Так', 'StockParts': ['A'], 'TolPartsMax': 0}))
    a, b = mk('A'), mk('B')
    ty = [{'Counts': {'A': 14, 'B': 7}, 'NumSheets': 150, 'ColorCount': 1}]          # A 2100 (≫ 1000), B 1050
    cl = E.classify(ty, [dict(a, No=1), dict(b, No=2)], p_)
    off = E.with_overrides(p_, {'StockEnabled': 'Ні'})
    cl0 = E.classify(ty, [dict(a, No=1), dict(b, No=2)], off)
    return (cl == {'A': 'stock', 'B': 'hard'} and cl0 == {'A': 'hard', 'B': 'hard'} and not E.is_deviation(a, 2100, p_)
            and E.is_deviation(a, 900, p_) and E.bounds(a, p_)[1] == E.STOCK_HI), (cl, cl0)
safe('v3.0.8', 'На склад: надлишок без ліміту і не в N; недодрук — у N; без галочки — звичайний допуск', stock_unit)


def stock_cpsat():
    rows = [R('A', 30000, 'Cyan'), R('B', 3000, 'Cyan')]
    parts_, p_, _ = read_input(fx('scp', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 0, 'TolerancePlusPct': 0}))
    q = E.with_overrides(p_, {'StockEnabled': 'Так', 'StockParts': frozenset({'B'}), 'MaxTypesPerPart': 1})
    r0 = cpsat_solver.solve_group(parts_, E.with_overrides(p_, {'MaxTypesPerPart': 1}), 1, 10, None, None, 8)
    r1 = cpsat_solver.solve_group(parts_, q, 1, 10, None, None, 8)
    pr = E.printed(r1['types'] or [])
    return (r0['types'] is None and r1['types'] is not None and pr['A'] == 30000 and pr['B'] >= 3000), (r0['state'], dict(pr))
safe('v3.0.8', 'CP-SAT: 1 тип без допуску неможливий; з B «на склад» — A точно, B із надлишком', stock_cpsat)


def stock_milp():
    rows = [R('A', 30000, 'Cyan'), R('B', 3000, 'Cyan')]
    parts_, p_, _ = read_input(fx('smp', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 0, 'TolerancePlusPct': 0}))
    q = E.with_overrides(p_, {'StockEnabled': 'Так', 'StockParts': frozenset({'B'})})
    r = exact_solver.solve_group(parts_, q, 1, 10, None, backend=exact_solver.backends()[-1])
    pr = E.printed(r['types'] or [])
    return r['types'] is not None and pr['A'] == 30000 and pr['B'] >= 3000 and r['excess'] == 0, (r['state'], dict(pr))
safe('v3.0.8', 'Запасний MILP: деталь на склад — без ліміту вгору і не в N', stock_milp)


def stock_run():
    names = [part['PartName'] for part in DEMO_PARTS[:2]]
    r = run_processing(str(INP), str(NF), str(T / 'stock'),
                       st(dict(USER, StockEnabled='Так', StockParts=names + ['Немає такої'])))
    v, ps = check_of(r), summary_of(r)
    pr = problems_of(r)
    ok_status = all(ps[n][9] in ('OK', 'На склад') for n in names)
    return (v['Самоперевірка'].startswith('OK') and ok_status and any('Немає такої' in str(x[1]) for x in pr)), \
        (v['Кількість типів аркушів'], v['Надлишок на склад, шт'], [ps[n][9] for n in names], v['Самоперевірка'])
safe('v3.0.8', 'Демо з деталями на склад: статус «На склад» / OK, V51 OK; відсутня в файлі деталь — повідомлення', stock_run)


def mutation_v51_v52():
    m = T / 'mut51.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Підсумок по деталях']
    hd = [c.value for c in ws_[1]]
    ws_.cell(2, hd.index('Статус') + 1).value = 'На склад'
    r = next(i for i in range(2, ws_.max_row + 1) if isinstance(ws_.cell(i, hd.index('Докупити кліше') + 1).value, int))
    ws_.cell(r, hd.index('Докупити кліше') + 1).value = 7
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V51' in bad and 'V52' in bad, bad
safe('Самоперевірка', 'V51 ловить «На склад» без вибору; V52 — підмінене «Докупити кліше»', mutation_v51_v52)


def mutation_v02_empty():
    m = T / 'mut02.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    ws_ = w['Типи аркушів']
    hd = [c.value for c in ws_[1]]
    ws_.cell(2, hd.index('Порожніх позицій') + 1).value = 3
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V02' in bad, bad
safe('Самоперевірка', 'V02 ловить порожні позиції, коли неповний аркуш не дозволено', mutation_v02_empty)


def precheck_foilmax_nofoil():
    r = PC.check_input(str(INP), S)
    msgs = [x for x in r['rows'] if 'фольга не вказана' in str(x[3])]
    names = PC.part_names(str(INP), S)
    return bool(msgs) and r['ok'] and len(names) == N_INP, (len(msgs), len(names))
safe('v3.0.8', '«Перевірити вхідний файл»: число в «К-сть елементів…» без Foil — інфо «не обмежує»; перелік деталей для складу',
     precheck_foilmax_nofoil)


def solvers_rows():
    v = check_of(main)
    av, miss = str(v.get('Розв’язувачі (доступні)')), str(v.get('Розв’язувачі (недоступні)'))
    return av.startswith('OR-Tools CP-SAT') and av.endswith('евристика (лише резерв)') and miss, (av, miss[:80])
safe('v3.0.8', '«Перевірка»: розв’язувачі в порядку пріоритету (CP-SAT → PuLP/… → евристика лише резерв) і недоступні з причиною',
     solvers_rows)


def gui_v308():
    import ast
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    grp = src_gui.split('GROUPS = {')[1].split('}')[0]
    ok = (all(k in grp for k in ('BuyFoilCliches', 'AllowPartialSheet', 'StockEnabled'))
          and ('part_names(' in fn.get('refresh_stock_list', '') or 'part_items(' in fn.get('refresh_stock_list', '')) and "params['StockParts'] = self.stock_checked()" in fn.get('collect_settings', '')
          and 'залишкового' in src_gui.lower())
    return ok, sorted(k for k in ('refresh_stock_list', 'stock_checked', 'update_stock_enabled') if k not in fn)
safe('Інтерфейс', 'v3.0.8: поля «Закуповувати кліше», «Неповний залишковий аркуш», «Деталі на склад» + перелік галочками', gui_v308)



# ---------------- v3.0.10: 3 режими елементів фольги в стовпці, нові стандартні значення ----------------
def fc_modes_unit():
    p_ = E.resolve_parameters({}, S)
    a, b, n = mk('A', foil='срібна листок верх', no=1), mk('B', foil='срібна листок низ', no=2), mk('N', no=3)
    by = {'A': a, 'B': b, 'N': n}
    def valid(flows, mode):
        q = E.with_overrides(p_, {'FoilClicheMix': mode})
        t = {'Flows': flows, 'Counts': dict(E.Counter(x for fl in flows for x in fl))}
        E.derive(t, by, q)
        return E.validate_type(t, by, q)
    rest = [['N'] * 3] * 6
    one = [['A'] * 3] + rest
    plain = [['A', 'A', 'N']] + rest
    mixed = [['A', 'B', 'B']] + rest
    mixed_plain = [['A', 'B', 'N']] + rest
    res = {m: (valid(one, m), valid(plain, m), valid(mixed, m), valid(mixed_plain, m)) for m in E.FC_MODES}
    exp = {E.FC_ONE: (True, False, False, False), E.FC_PLAIN: (True, True, False, False),
           E.FC_MIXED: (True, False, True, False), E.FC_ANY: (True, True, True, True)}
    return res == exp, res
safe('v3.0.10', 'Елементи фольги в стовпці: лише один / один + без фольги / різні — допустимі розкладки', fc_modes_unit)


def fc_parse_defaults():
    vals = [E.foil_cliche_mode(v) for v in ('Заборонено', 'Дозволено', '2', 'один елемент і деталі без фольги')]
    try:
        E.foil_cliche_mode('може')
        err = False
    except ValueError:
        err = True
    s0 = E.resolve_parameters({}, S0)               # settings.json зберігає коди (i18n) — порівнюємо нормалізоване
    d = (DEFAULTS['FoilClicheMix'], DEFAULTS['EmbossMode'], DEFAULTS['MaxTypesPerPart'])
    ok = (vals == [E.FC_ONE, E.FC_ANY, E.FC_PLAIN, E.FC_PLAIN] and err and d == (E.FC_ANY, E.EMB_ANY, 2)
          and (s0['FoilClicheMix'], s0['EmbossMode'], s0['MaxTypesPerPart']) == d
          # v3.8.1: з i18n migrate() зберігає машинний код (fc_any), підпис дає foil_cliche_mode()
          and E.foil_cliche_mode(E.migrate({'FoilClicheMix': 'Дозволено'})[0]['FoilClicheMix']) == E.FC_ANY)
    return ok, (vals, err, d)
safe('v3.0.10', 'Старі значення Заборонено/Дозволено → нові режими; стандартно: різні елементи, будь-який мікс конгреву, 2 типи',
     fc_parse_defaults)


def fc_runs():
    out = {}
    for m in E.FC_MODES:
        r = run_processing(str(INP), str(NF), str(T / ('fc' + str(E.FC_MODES.index(m)))),
                           st({'FoilClicheMix': m, 'TolPartsMax': 25}))
        v = check_of(r)
        sc = str(v['Самоперевірка'])
        errs = set(sc.replace('ПОМИЛКА:', '').replace(' ', '').split(',')) if sc.startswith('ПОМИЛКА') else set()
        out[m] = (sc, v['Кількість типів аркушів'], _flows_mixed(r))
        out[m] = out[m] + (errs,)
    # v3.2.2: тест перевіряє ПРАВИЛА СТОВПЦЯ (V20 і незалежний розбір «Схем»), а не якість плану за коротким лімітом:
    # у режимі «лише один елемент» за 10 с точна модель може не встигнути, і план має порушення допуску — це V07,
    # чесно показане на «Проблемах» (V24 OK). Будь-яка інша помилка самоперевірки — провал тесту.
    ok = all(v[3] <= {'V07'} for v in out.values()) and not out[E.FC_ONE][2]
    return ok, {k: v[:3] for k, v in out.items()}
safe('v3.0.10', 'Демо в 4 режимах фольги: правила стовпця (V20) і незалежний розбір «Схем» — без змішаних стовпців; '
     'самоперевірка без помилок, крім можливого V07 (допуск за коротким лімітом)', fc_runs)


def gui_v310():
    grp = src_gui.split('GROUPS = {')[1].split('}')[0]
    tir = grp.split("'Тираж, допуск, приладка': [")[1].split(']')[0]
    return tir.strip().startswith("'UseMakereadyNorms'") and "'FoilClicheMix': FCL" in src_gui, tir[:60]
safe('Інтерфейс', 'v3.0.10: «Враховувати норми приладки» — першим у «Тираж, допуск, приладка»; 3 режими елементів фольги', gui_v310)

def gui_v311():
    return ('Різні кольори в одному потоці — заборонено.' in src_gui
            and '«10+10» = 20, дробові — вниз; порожньо — без обмеження' not in src_gui), ''
safe('Інтерфейс', 'v3.0.11: у вкладці «Фольга і тиснення» напис «Різні кольори в одному потоці — заборонено»', gui_v311)



# ---------------- v3.1.0: пул, кеш, межа, альтернативи, «що заважає», Парето, детермінізм, допуск 999 999 999 % ----------------
from engine import pool as PL


def fc4_mixed_layout():
    p_ = E.resolve_parameters({}, st({'FoilClicheMix': E.FC_MIXED}))
    a, b, n = mk('A', foil='срібна листок верх', no=1), mk('B', foil='срібна листок низ', no=2), mk('N', no=3)
    st_ = E.layout({'A': 2, 'B': 1, 'N': 18}, [a, b, n], p_)          # 3 фольги = 1 повний стовпець з 2 елементами
    bad = E.layout({'A': 2, 'N': 19}, [a, n], p_)                      # 2 фольги — стовпець довелося б добити деталлю без фольги
    q = E.with_overrides(p_, {'AllowPartialSheet': 'Так'})
    part = E.layout({'A': 2, 'N': 18}, [a, n], q)
    fl = next((f for f in (part or {}).get('Flows', []) if 'A' in f), [])
    return (st_ is not None and bad is None and sorted(fl) == sorted(['A', 'A', E.EMPTY])
            and E.foil_cliche_mode('4') == E.FC_MIXED and E.foil_cliche_mode('Різні елементи фольги') == E.FC_ANY), fl
safe('v3.1.0', 'Новий режим «Різні елементи фольги, крім деталей без фольги»: різні елементи в стовпці, без деталей без '
     'фольги; стара назва «Різні елементи фольги» = «… + елементи без фольги»', fc4_mixed_layout)


def tol_huge():
    p_ = E.resolve_parameters({}, st({'TolerancePlusPct': '999999999', 'ToleranceMinusPct': 999999999}))
    x = mk('A')
    lo, hi = E.bounds(x, p_)
    r = run_processing(str(INP), str(NF), str(T / 'tolhuge'), st({'TolerancePlusPct': 999999999, 'ToleranceMinusPct': 0,
                                                                 'TolPartsMax': 300}))
    v = check_of(r)
    return (lo == 1 and hi >= 10 ** 10 and v['Самоперевірка'].startswith('OK')
            and v['Кількість порушень'] <= 1), (lo, hi, v['Кількість типів аркушів'], v['Самоперевірка'])
safe('v3.1.0', 'Допуск угору / униз до 999 999 999 %: межі 1 … q·(1 + 9 999 999,99); демо рахується, самоперевірка OK', tol_huge)


def lb_unit():
    p_ = E.resolve_parameters({}, st({'FoilClicheMix': E.FC_ONE}))
    comp = [mk(f'F{i}', foil=f'срібна елемент {i}', no=i + 1) for i in range(9)]
    lb, why = PL.lower_bound(comp, p_)
    return lb == 2 and why == 'потоки фольги', (lb, why)        # 9 елементів, ≤ 7 стовпців фольги на аркуші
safe('v3.1.0', 'Нижня межа: 9 різних елементів фольги при 7 потоках → щонайменше 2 типи («потоки фольги»)', lb_unit)


def pool_master_unit():
    rows = [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan'), R('C', 12000, 'Cyan'), R('D', 9000, 'Cyan')]
    parts_, p_, _ = read_input(fx('pool', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 0}))
    ref = cpsat_solver.solve_group(parts_, p_, 3, 10, None, None, 2)['types']     # розкладка точної моделі серед «шуму» пулу
    pats = PL.collect(parts_, p_, [ref], gen_pairs=True)
    r = PL.master(parts_, p_, pats, len(ref), 10, 2)
    k_ref, k_new = E.plan_key(ref, parts_, p_), E.plan_key(r['types'] or [], parts_, p_)
    return (len(pats) > len(ref) and r['types'] and k_new <= k_ref), (len(pats), k_ref[:4], k_new[:4])
safe('v3.1.0', 'Пул розкладок + головна модель: з пулу (точна модель + одиночні + пари) вибирає план, не гірший за найкращий у пулі',
     pool_master_unit)


def cache_unit():
    rows = [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan')]
    parts_, p_, _ = read_input(fx('cache', rows), st({'MinSheetsPerType': 0}))
    t = E.build_type(parts_, p_)[0]
    PL.cache_save(parts_, [t])
    ok1 = len(PL.cache_plans_valid(parts_, p_)) >= 1
    q = E.with_overrides(p_, {'CMYKPantoneMix': 'Заборонено'})
    ok2 = len(PL.cache_plans_valid(parts_, q)) >= 1
    other = [dict(parts_[0], RequiredQty=3001), parts_[1]]
    ok3 = PL.cache_load(other) == []
    f = PL.cache_dir() / (PL.group_key(parts_) + '.json')
    f.unlink(missing_ok=True)
    return ok1 and ok2 and ok3, (ok1, ok2, ok3)
safe('v3.1.0', 'Кеш розв’язків: план зберігається, перевіряється за поточних параметрів; інший тираж — інший ключ', cache_unit)


def det_unit():
    rows = [R(f'P{i}', 1000 * (i + 2), 'Cyan') for i in range(9)]
    parts_, p_, _ = read_input(fx('det', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 9}))
    p_['_Det'] = True
    out = []
    for _ in range(2):
        r = cpsat_solver.solve_group(parts_, p_, 4, 3, None, None, 4)
        out.append(sorted((tuple(sorted(t['Counts'].items())), t['NumSheets']) for t in r['types'] or []))
    return bool(out[0]) and out[0] == out[1], len(out[0])
safe('v3.1.0', 'Детермінований режим: два однакові запуски CP-SAT дають однаковий результат', det_unit)


def alt_unit():
    rows = [R(f'P{i}', 2100 * (i % 3 + 1), 'Cyan') for i in range(6)]
    parts_, p_, _ = read_input(fx('alt', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 6, 'TolerancePlusPct': 30}))
    base = cpsat_solver.solve_group(parts_, p_, 2, 5, None, None, 4, exact_k=True)['types']
    alts = PL.alternatives(parts_, p_, base, 2, 5, 4, 20)
    sets = [PL.pair_set(base)] + [PL.pair_set(a) for a in alts]
    return bool(alts) and len({frozenset(x) for x in sets}) == len(sets), (len(alts),)
safe('v3.1.0', 'Альтернативи: інша розкладка з тією самою кількістю типів, відрізняється парами деталей', alt_unit)


def blockers_unit():
    rows = [R('A', 21000, 'Cyan'), R('B', 21000, 'Cyan'), R('X', 500, 'Cyan')]
    parts_, p_, _ = read_input(fx('blk', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 0, 'TolerancePlusPct': 0}))
    res = PL.blockers(parts_, p_, 2, 5, 4)
    d = {x['PartName']: (a, b) for x, a, b in res}
    return d.get('X') is not None and PL.YES in d['X'] and all(v in (PL.YES, PL.NO, PL.UNKNOWN) for a in d.values() for v in a), d
safe('v3.1.0', '«Що заважає»: деталь із дуже малим тиражем виявлено як ту, що додає тип', blockers_unit)


def outputs_v310():
    w = load_workbook(main, data_only=True)
    v = {r[0]: r[1] for r in w['Перевірка'].iter_rows(min_row=2, values_only=True)}
    ph = [c.value for c in w['Ціна типів'][1]] if 'Ціна типів' in w.sheetnames else []
    rh = [c.value for c in w['Резерв типів'][1]]
    ok = ('Ядер процесора' in v and v.get('Відтворюваний результат (детермінований режим)') == 'Так'
          and any('Парето' in str(h) for h in ph) and 'Статус (v3.3.0)' in ph and 'Надтираж, шт' in ph and 'Що визначає нижню межу' in rh and 'Розкладок у пулі' in rh
          and 'Що заважає' in w.sheetnames)
    return ok, (ph, w.sheetnames[-6:])
safe('v3.1.0', '«Перевірка»: ядра, детермінований режим; «Ціна типів» з Парето і надтиражем; «Резерв типів»: межа і пул; '
     'лист «Що заважає»', outputs_v310)


def mutation_v54():
    m = T / 'mut54.xlsx'
    shutil.copy(main, m)
    w = load_workbook(m)
    if 'Ціна типів' not in w.sheetnames:
        return False, 'немає листа'
    ws_ = w['Ціна типів']
    r = next((i for i in range(2, ws_.max_row + 1) if isinstance(ws_.cell(i, 1).value, int)), None)
    ws_.cell(r, 7).value = 'ні' if ws_.cell(r, 7).value == 'так' else 'так'
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V54' in bad, bad
safe('Самоперевірка', 'V54 ловить неправильну позначку Парето на «Ціні типів»', mutation_v54)


def bench_files():
    fs = sorted(x.name for x in (ROOT / 'tests' / 'benchmarks').glob('B*.xlsx'))
    base = json.loads((ROOT / 'tests' / 'benchmarks' / 'baseline.json').read_text(encoding='utf-8'))
    return len(fs) >= 7 and all(Path(f).stem in base for f in fs) and (ROOT / '07_run_benchmarks.bat').exists(), fs
safe('v3.1.0', 'Еталонні замовлення: 7 файлів, еталон baseline.json для кожного, 07_run_benchmarks.bat', bench_files)


# ---------------- v3.2.0: локальне доуточнення, режими розрахунку, суперечливі перемикачі ----------------
def lns_unit():
    rows = [R(f'L{i}', q, 'Cyan') for i, q in enumerate((2000, 3000, 5600, 5600, 21200, 1600, 1600, 5000, 13400, 8200))]
    parts_, p_, _ = read_input(fx('lns', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 3}))
    p_['_Det'] = True
    h = E.solve_heuristic(parts_, p_)[0]
    k0 = E.plan_key(h, parts_, p_)
    new, stt = PL.lns(parts_, p_, h, 12, 4, 3)
    k1 = E.plan_key(new, parts_, p_)
    by = {x['PartName']: x for x in parts_}
    ok = k1 <= k0 and stt['steps'] >= 1 and all(E.validate_type(t, by, p_) for t in new) and E.types_limit_ok(new, p_)
    return ok, (k0[:5], k1[:5], stt['steps'], stt['accepted'])
safe('v3.2.0', 'Доуточнення 2–3 типів: план не гірший за початковий, усі типи допустимі, межа типів на деталь дотримана', lns_unit)


def base_print_unit():
    rows = [R('A', 4200, 'Cyan'), R('B', 4200, 'Cyan')]
    parts_, p_, _ = read_input(fx('bp', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 0}))
    r = cpsat_solver.solve_group(parts_, p_, 1, 5, None, None, 2, base_print={'A': 2100}, base_types={'A': 1})
    pr = E.printed(r['types'] or [])
    return bool(r['types']) and pr['A'] + 2100 == 4200 and pr['B'] == 4200 and not r['excess'], (r['state'], dict(pr))
safe('v3.2.0', 'CP-SAT з тиражем зафіксованих типів: допуск діє на суму (A: 2100 зафіксовано + 2100 = 4200 точно)', base_print_unit)


def modes_unit():
    c1 = E.solver_config(dict(S, solver=dict(S['solver'], calc_mode='Легкий', group_time_limit_sec=999)))
    c2 = E.solver_config(dict(S, solver=dict(S['solver'], calc_mode='Ручний', group_time_limit_sec=77, lns_time_sec=0)))
    c3 = E.solver_config(dict(S, solver=dict(S['solver'], calc_mode='важкий')))
    try:
        E.solver_config(dict(S, solver=dict(S['solver'], calc_mode='Турбо')))
        err = False
    except ValueError:
        err = True
    rec = (E.recommended_mode(2), E.recommended_mode(6), E.recommended_mode(16))
    ok = (c1['group_time_limit_sec'] == 10 and c1['workers'] == 4 and c2['group_time_limit_sec'] == 77
          and c2['lns_time_sec'] == 0 and c3['calc_mode'] == 'Важкий' and c3['workers'] == 16 and err
          and rec == ('Легкий', 'Середній', 'Важкий') and E.solver_config(S0)['calc_mode'] == 'Середній')
    return ok, (c1['group_time_limit_sec'], c2['group_time_limit_sec'], c3['workers'], rec)
safe('v3.2.0', 'Режими розрахунку: Легкий/Середній/Важкий перекривають ручні ліміти, Ручний — ні; невідомий режим → помилка; '
     'рекомендація за ядрами; стандартно «Середній»', modes_unit)


def conflicts_unit():
    c = E.option_conflicts(dict(DEFAULTS, FoilNoneMix='Заборонено'))
    c0 = E.option_conflicts(dict(DEFAULTS, TolPartsMax=0))
    cz = E.option_conflicts(dict(DEFAULTS, TolerancePlusPct=0, ToleranceMinusPct=0))
    p1 = E.resolve_parameters({}, st({'FoilNoneMix': 'Заборонено', 'FoilClicheMix': E.FC_ANY}))
    p2 = E.resolve_parameters({}, st({'FoilNoneMix': 'Заборонено', 'FoilClicheMix': E.FC_PLAIN}))
    ok = (set(c['values'].get('FoilClicheMix', {})) == {E.FC_PLAIN, E.FC_ANY}
          and set(c0['fields']) == {'TolerancePlusPct', 'ToleranceMinusPct'} and set(cz['fields']) == {'TolPartsMax'}
          and not E.option_conflicts(DEFAULTS)['values'] and p1['FoilClicheMix'] == E.FC_MIXED
          and p2['FoilClicheMix'] == E.FC_ONE and any('суперечить' in str(w[0]) for w in p1['_KeyWarns']))
    return ok, (p1['FoilClicheMix'], p2['FoilClicheMix'])
safe('v3.2.0', 'Суперечливі перемикачі: «без фольги» тьмяне при «Мікс з фольгою і без» = Заборонено, рівнозначна заміна '
     'з повідомленням; N = 0 → допуск неактивний; допуск 0/0 → N неактивне', conflicts_unit)


def lns_run():
    r = run_processing(str(INP), str(NF), str(T / 'lnsrun'),
                       st({'TolPartsMax': 25}, solver=dict(S['solver'], lns_time_sec=8)))
    v = check_of(r)
    w = load_workbook(r, data_only=True)
    rh = [c.value for c in w['Резерв типів'][1]]
    notes = ' '.join(str(x[rh.index('Стан розрахунку')]) for x in w['Резерв типів'].iter_rows(min_row=2, values_only=True))
    return v['Самоперевірка'].startswith('OK'), (v['Кількість типів аркушів'], v['Самоперевірка'], 'доуточнення' in notes)
safe('v3.2.0', 'Демо з доуточненням: самоперевірка OK', lns_run)


def gui_v320():
    import ast
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    ok = ('option_conflicts(' in fn.get('apply_conflicts', '') and 'setEnabled' in fn.get('apply_conflicts', '')
          and 'MODE_PRESETS' in fn.get('apply_mode', '') and "s['solver']['calc_mode']" in fn.get('collect_settings', ''))
    return ok, sorted(k for k in ('apply_conflicts', 'apply_mode') if k not in fn)
safe('Інтерфейс', 'v3.2.0: режим розрахунку (поля неактивні, крім «Ручний»); суперечливі значення тьмяні з підказкою', gui_v320)

def part_items_new_code():
    items = PC.part_items(str(INP), S)
    d = dict(items)
    expected = [(part['PartName'], part.get('NewItem')) for part in read_input(INP, S)[0]]
    return items == expected and len(items) == N_INP, items[:2]
safe('v3.2.3', 'Перелік «Деталі на склад»: назва + New Item number з вхідного файла; part_names без змін', part_items_new_code)
def gui_v323():
    import ast
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    ok = ("'Файл налаштувань'" in src_gui and 'explorer /select,' in fn.get('select_in_folder', '')
          and 'user_settings.json' in fn.get('show_settings_file', '') and 'part_items(' in fn.get('refresh_stock_list', '')
          and 'self.save_user(s, remember=True' in fn.get('show_settings_file', ''))
    return ok, sorted(k for k in ('show_settings_file', 'select_in_folder', '_params_sig') if k not in fn)
safe('Інтерфейс', 'v3.2.3: кнопка «Файл налаштувань» — папка програми з виділеним файлом параметрів; новий код у переліку складу',
     gui_v323)
def stock_numbering():
    rows = [R('A', 100, 'Cyan'), R('Z', 0, 'Cyan'), R('B', 200, 'Cyan'), R('C', 300, 'Cyan')]
    f = fx('numb', rows)
    eng = {x['PartName']: x['No'] for x in read_input(f, S)[0]}
    gui = {n: i for i, (n, _) in enumerate(PC.part_items(str(f), S), 1)}
    demo = {x['PartName']: x['No'] for x in read_input(INP, S)[0]}
    gdemo = {n: i for i, (n, _) in enumerate(PC.part_items(str(INP), S), 1)}
    src_ok = "f'#{no[n]:02d}" in src_gui
    return eng == gui == {'A': 1, 'B': 2, 'C': 3} and demo == gdemo and src_ok, (eng, gui, src_ok)
safe('v3.2.4', 'Перелік «Деталі на склад»: № (#01…) = № деталі в результаті; тираж 0 не зсуває нумерацію',
     stock_numbering)
# ---------------- v3.3.0 ----------------
def foil_colors():
    M = E.DEFAULT_MATERIALS
    cases = {'Срібний Листок + фільтр': 'silver', 'Золотий __/__': 'gold', 'Фольга зелена': 'green',
             'Фольга червона': 'red', 'Голограма срібна': 'hologram', 'Rose gold': 'rose_gold',
             'Light blue': 'light_blue', 'Синя': 'blue', 'Бурштинова': 'amber', 'Фіолетова': 'violet',
             'Бордова': 'burgundy', 'Чорний матовий': 'black', 'amber': 'amber'}
    got = {k: E.foil_material(k, M) for k in cases}
    unknown = (E.foil_material('Стабільний листок', M), E.foil_material('Фольга X верх', M), E.foil_material('Фольга X низ', M))
    sc = all(selfcheck._mat(k, M) == v for k, v in got.items()) and selfcheck._mat('Стабільний листок', M) == unknown[0]
    s0 = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))['foil_materials']
    legacy = {'срібна': M['silver'], 'золота': M['gold']}
    normalized_legacy = E.material_registry({'foil_materials': legacy})
    ok = (got == cases and unknown[0] == 'стабільний листок' and unknown[1] != unknown[2] and sc
          and set(s0) == set(M) and len(M) >= 25 and not E.material_known('Стабільний листок', M)
          and set(normalized_legacy) == {'silver', 'gold'}
          and E.foil_color_norm('Срібний', legacy)[0] == 'silver')
    return ok, {k: v for k, v in got.items() if cases[k] != v} or unknown
safe('v3.3.0', 'Кольори фольги: 25 кольорів (UA/EN), ключ з початку слова, нерозпізнана назва — окремий колір цілою назвою; '
     'самоперевірка рахує так само', foil_colors)
def hierarchy_static():
    k = E.plan_key([], [], E.resolve_parameters({}, S))
    cps = (ROOT / 'engine' / 'cpsat_solver.py').read_text(encoding='utf-8')
    pls = (ROOT / 'engine' / 'pool.py').read_text(encoding='utf-8')
    rules_txt = ' '.join(r['plain_language'] for r in E.rules(E.resolve_parameters({}, S), S))
    ok = (len(k) == 8 and 'md.Minimize(big * soft + issued' in cps and 'md.Minimize(big * sum(devs) + issued' in pls
          and 'менше деталей з допуском' in rules_txt and 'менший розкид' in rules_txt and 'СПІЛЬНИЙ' in rules_txt)
    return ok, k
safe('v3.3.0', 'Канонічна ієрархія: порушення → понад N → типи → порожні позиції → деталі з допуском → аркуші → розкид — '
     'у порівнянні планів, CP-SAT (фаза B), пулі розкладок і текстах правил', hierarchy_static)
def hierarchy_cpsat():
    rows = [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan'), R('C', 12000, 'Cyan')]
    parts_, p_, _ = read_input(fx('h33', rows), st({'MinSheetsPerType': 0}))
    q = E.with_overrides(p_, {'TolPartsMax': 3})                 # допуск дозволено, але точний план існує
    r = cpsat_solver.solve_group(parts_, q, 2, 10, None, None, 4)
    pr = E.printed(r['types'] or [])
    return bool(r['types']) and all(pr[x['PartName']] == x['RequiredQty'] for x in parts_), dict(pr)
safe('v3.3.0', 'CP-SAT: при дозволеному N, але можливому точному плані — усі деталі точно в кількість (критерій 4)',
     hierarchy_cpsat)
def global_n():
    rows = [R('A1', 3000, 'Cyan'), R('A2', 6000, 'Cyan'), R('A3', 12000, 'Cyan'),
            R('B1', 2000, 'Magenta'), R('B2', 2000, 'Magenta'),
            R('C1', 2000, 'Yellow'), R('C2', 2000, 'Yellow')]
    s_ = st({'MinSheetsPerType': 0, 'TolPartsMax': 1, 'MaxColorsPerSheet': 1, 'TolerancePlusPct': 15})
    r = run_processing(str(fx('gn', rows)), str(NF), str(T / 'gn'), s_)
    v, ps = check_of(r), summary_of(r)
    dev = sum(1 for n, x in ps.items() if x[6] != x[3])
    left = [p_.name for p_ in (T / 'gn').iterdir() if p_.name.startswith('.pps_staging_')]
    ok = (v['Самоперевірка'].startswith('OK') and v['Деталей з тиражем ≠ замовленому (у допуску)'] <= 1 and not left
          and 'Версії розв’язувачів' in v and 'ortools' in str(v['Версії розв’язувачів']))
    return ok, (v['Кількість типів аркушів'], dev, v['Статус'], v['Самоперевірка'], left)
safe('v3.3.0', 'Спільний N на 3 групи (N = 1): деталей з допуском ≤ N, самоперевірка OK; версії розв’язувачів на «Перевірці»; '
     'тимчасова папка після публікації прибрана', global_n)
def mutation_v53():
    w = load_workbook(main, rich_text=True)
    if 'Альтернативні розкладки' not in w.sheetnames:
        return True, 'альтернатив немає (лист відсутній)'
    ws_ = w['Альтернативні розкладки']
    r = next((i for i in range(2, ws_.max_row + 1) if isinstance(ws_.cell(i, 4).value, int)), None)
    if r is None:
        return True, 'альтернатив не знайдено за ліміт — мутацію не застосовано'
    ws_.cell(r, 4).value = ws_.cell(r, 4).value * 3
    m = T / 'mut53.xlsx'
    w.save(m)
    pp = resolve_parameters({}, SM)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(INP), str(NF), pp, SM) if c[2] != 'OK']
    return 'V53' in bad, bad
safe('Самоперевірка', 'V53 (повна) ловить альтернативу з утричі більшим тиражем типу', mutation_v53)
def staging_cancel_src():
    rp = (ROOT / 'src' / 'run_process.py').read_text(encoding='utf-8')
    pr = (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8')
    ok = ('self.rid in p.name' in rp and '_run_id=self.rid' in rp and '.pps_staging_' in pr and 'publish(stage, out)' in pr
          and pr.index('publish(stage, out)') > pr.index('selfcheck.attach('))
    return ok, ''
safe('v3.3.0', 'Результат публікується в output лише після самоперевірки; скасування видаляє тільки файли свого запуску',
     staging_cancel_src)
def honest_status():
    vs = (ROOT / 'engine' / 'variants.py').read_text(encoding='utf-8')
    w = load_workbook(main, data_only=True)
    ph = list(w['Ціна типів'].iter_rows(values_only=True)) if 'Ціна типів' in w.sheetnames else []
    st_col = [r[8] for r in ph[1:] if r and len(r) > 8]
    ok = ('не встановлено' in vs and 'знайдено за ліміт' in vs and ph and ph[0][8] == 'Статус (v3.3.0)'
          and all(x in ('основний результат', 'мінімум аркушів доведено', 'найкраще знайдене за ліміт часу (не доведено)',
                        'доведено') for x in st_col))
    return ok, st_col
safe('v3.3.0', 'Чесні статуси: «Ціна типів» (доведено / знайдено за ліміт), пошук мінімального N / допуску («не встановлено»)',
     honest_status)
# ---------------- v3.3.2 ----------------
def tighten_unit():
    """v3.3.2: план, знайдений перевіркою мінімуму на k − 1 типів, приймається (у 3.3.0 відкидався — B2: 5 типів замість 4)."""
    parts_, p_, _ = read_input(ROOT / 'tests' / 'benchmarks' / 'B1_labels_8.xlsx', st({'MinSheetsPerType': 0}))
    p_['_Det'] = True
    start = cpsat_solver.solve_group(parts_, p_, 3, 3, None, None, 4, exact_k=True)['types']       # навмисно 3 типи
    if not start or len(start) != 3:
        return False, 'не вдалося побудувати стартовий план на 3 типи'
    cfg = E.solver_config(st(solver=dict(S['solver'], workers=4)))
    res = dict(state='feasible', k=3, types=start, proven=False, excess=0, dev={})
    new, d = E.tighten_types(parts_, p_, res, PL.lower_bound(parts_, p_)[0], 4, cfg)
    by = {x['PartName']: x for x in parts_}
    ok = (new['k'] < 3 and d == 3 - new['k'] and all(E.validate_type(t, by, p_) for t in new['types'])
          and E.plan_key(new['types'], parts_, p_) < E.plan_key(start, parts_, p_) and not new.get('excess'))
    return ok, (new['k'], d, new['proven'])
safe('v3.3.2', 'Перевірка мінімуму типів: знайдений план на менше типів приймається (3 → ≤ 2), усі типи допустимі', tighten_unit)
def tighten_wired():
    pr = (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8')
    body = pr.split('def solve_one(')[1].split('def devs_of(')[0]
    return 'tighten_types(comp, q_g, res, clique, limit, cfg)' in body and "chk, _ = solve_group_any" not in body, ''
safe('v3.3.2', 'Точна модель групи викликає tighten_types (стара перевірка, що відкидала план, прибрана)', tighten_wired)
def bench_verdict():
    sys.path.insert(0, str(ROOT / 'tools'))
    import benchmark as BM
    b = dict(types=4, good=5525, viol=0)
    cases = [(dict(types=5, good=5600, viol=0), 'ПОМИЛКА'),        # B2 у 3.3.0: на тип більше
             (dict(types=4, good=5500, viol=0), 'КРАЩЕ'),
             (dict(types=4, good=5570, viol=0), 'OK'),              # +0,8 % аркушів — у допуску 1 %
             (dict(types=4, good=5600, viol=0), 'ПОМИЛКА'),         # +1,4 % аркушів
             (dict(types=3, good=6000, viol=0), 'КРАЩЕ'),           # менше типів ціною аркушів — за ієрархією краще
             (dict(types=3, good=5000, viol=1), 'ПОМИЛКА'),         # порушення — найвищий критерій
             (dict(types=4, good=5525, viol=0, selfcheck='ПОМИЛКА: V07'), 'ПОМИЛКА')]
    got = [BM.verdict(dict(r, selfcheck=r.get('selfcheck', 'OK (56/56)')), b) for r, _ in cases]
    base = json.loads((ROOT / 'tests' / 'benchmarks' / 'baseline.json').read_text(encoding='utf-8'))
    # v3.3.6: еталон B2 оновлено до кращого результату (3 типи) — перевіряється, що його не послаблено (не більше 4)
    return got == [e for _, e in cases] and base['B2_labels_15']['types'] <= 4, (got, base['B2_labels_15']['types'])
safe('v3.3.2', 'Еталони: порівняння за ієрархією (порушення → типи → аркуші); еталон B2 не гірший за 4 типи', bench_verdict)
# ---------------- v3.3.3: лаки ВД / УФ по сторонах у результаті ----------------
def lacquer_sides_run():
    rows = [R('A', 6000, 'CMYK + CMYK', 'ВД лак матовий + ВД лак глянцевий', 'Glossy + Matt'),
            R('B', 3000, 'CMYK + CMYK', 'ВД лак матовий + ВД лак глянцевий', 'Glossy + Matt'),
            R('C', 12000, 'CMYK', 'ВД лак матовий', 'Glossy')]
    src = fx('lacsides', rows)
    s_ = st({'MinSheetsPerType': 0, 'TolPartsMax': 3}, export_pdf=True)
    r = run_processing(str(src), str(NF), str(T / 'lacsides'), s_)
    w = load_workbook(r)
    ws_ = w['Типи аркушів']
    hd = [c.value for c in ws_[1]]
    d = dict(zip(hd, next(ws_.iter_rows(min_row=2, values_only=True))))
    sch = [str(c.value) for row in w['Схеми'].iter_rows() for c in row if isinstance(c.value, str)]
    cell = next(v for v in sch if v.startswith('#01'))
    head = next(v for v in sch if v.startswith('T1 — '))
    ok = (check_of(r)['Самоперевірка'].startswith('OK')
          and d['Лаки'] == 'лице: ВД 1-го прогону: ВД лак матовий; ВД 2-го прогону: —; УФ: Glossy | зворот: ВД 1-го прогону: ВД лак глянцевий; ВД 2-го прогону: —; УФ: Matt'
          and 'зворот: Matt:' in str(d['УФ-лак: типи'])
          and 'зворот: ВД лак глянцевий:' in str(d['Лак ВД 1-ий прогін'])
          and 'Зв ВД 1: ВД лак глянцевий' in cell and 'Зв УФ: Matt' in cell and 'ВД 1: ВД лак матовий' in cell
          and 'УФ-лак: Glossy' in head and 'ВД 1-го прогону: ВД лак глянцевий' in head
          and 'Зворот: фарби; ВД 1; ВД 2; УФ' in sch)
    return ok, (d['Лаки'], cell.replace('\n', ' / '))
safe('v3.3.3', 'Лаки ВД / УФ лиця і звороту: обидва прогони, «Типи аркушів», клітинка схеми, заголовок, '
     'легенда; самоперевірка OK', lacquer_sides_run)
def mutation_lacquer():
    m = T / 'mutlac.xlsx'
    shutil.copy(next((T / 'lacsides').glob('PrintPlan_*.xlsx')), m)
    w = load_workbook(m)
    c = next(c for row in w['Схеми'].iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith('#') and 'Зв УФ: ' in c.value)
    c.value = '\n'.join(l for l in c.value.split('\n') if not l.startswith('Зв УФ: '))
    ws_ = w['Типи аркушів']
    ws_.cell(2, [x.value for x in ws_[1]].index('Лаки') + 1).value = 'ВД 1-го прогону: —; ВД 2-го прогону: —; УФ: —'
    w.save(m)
    s_ = st({'MinSheetsPerType': 0, 'TolPartsMax': 3}, export_pdf=False)
    pp = resolve_parameters({}, s_)
    pp['_Norms'] = read_norms(NF)
    bad = [c[0] for c in selfcheck.run(str(m), str(T / 'lacsides.xlsx'), str(NF), pp, s_) if c[2] != 'OK']
    return 'V21' in bad and 'V46' in bad, bad
safe('Самоперевірка', 'v3.3.3: V21 ловить прибраний «Зв УФ:» у клітинці, V46 — підмінену колонку «Лаки»', mutation_lacquer)
# ---------------- v3.3.4: заливка фольги за фактичними кольорами, рамка УФ звороту, колір у легенді, «Деб:» у V21 ----------------
def scheme_v334():
    rows = [R('A', 6300, 'CMYK + CMYK', None, 'Glossy + Matt', 'Срібний листок'),
            R('B', 2100, 'CMYK + CMYK', None, ' + Matt', 'Фольга Mat'),
            R('C', 2100, 'CMYK', None, None, None, None, 'Deboss'),
            R('D', 4200, 'CMYK + K', None, 'Glossy', 'Золотий __/__')]
    src = fx('sch334', rows)
    s_ = st({'MinSheetsPerType': 0, 'TolPartsMax': 4, 'DebossMode': 'Разом із деталями без Debossing'}, export_pdf=True)
    r = run_processing(str(src), str(NF), str(T / 'sch334'), s_)
    w = load_workbook(r)
    sh = w['Схеми']
    heads = [c.value for row in sh.iter_rows() for c in row if isinstance(c.value, str) and re.match(r'^T\d+ — ', c.value)]
    cells = {}
    for row in sh.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith('#') and '\n' in c.value:
                cells.setdefault(c.value.split('\n')[0], (c.fill.fgColor.rgb[-6:], c.border.left.style))
    leg, j = [], None
    for row in sh.iter_rows(min_row=4):
        vals = [c.value for c in row]
        if 'Фольга (колір)' in vals:
            j = vals.index('Фольга (колір)')
        elif j is not None and isinstance(vals[j], str) and vals[j] != '—':
            leg.append(vals[j])
    ok = (check_of(r)['Самоперевірка'].startswith('OK')
          and 'сірий — срібна' not in str(sh['A2'].value)
          and any('заливка: срібна — сірий; Фольга Mat — фіолетовий (колір не розпізнано)' in h for h in heads)
          and any('заливка: золота — жовтий' in h for h in heads)
          and cells.get('#01') == ('D9D9D9', 'double') and cells.get('#02') == ('B4A7D6', 'mediumDashed')
          and cells.get('#04') == ('FFD966', 'thick') and cells.get('#03') == ('FFFFFF', 'thin')
          and {'Срібний листок (срібна)', 'Фольга Mat (колір не розпізнано)', 'Золотий __/__ (золота)'} <= set(leg))
    return ok, (cells, sorted(set(leg)))
safe('v3.3.4', 'Схема: заливка розшифрована за фактичними кольорами фольги; рамка УФ — лице / зворот / обидві; '
     'легенда «Фольга (колір)»; самоперевірка OK', scheme_v334)
def mutation_v334():
    m = T / 'mut334.xlsx'
    shutil.copy(next((T / 'sch334').glob('PrintPlan_*.xlsx')), m)
    w = load_workbook(m)
    sh = w['Схеми']
    c = next(c for row in sh.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith('#') and 'Деб: ' in c.value)
    c.value = '\n'.join(l for l in c.value.split('\n') if not l.startswith('Деб: '))
    j = None
    for row in sh.iter_rows(min_row=4):
        vals = [x.value for x in row]
        if 'Фольга (колір)' in vals:
            j = vals.index('Фольга (колір)')
        elif j is not None and vals[j] == 'Фольга Mat (колір не розпізнано)':
            row[j].value = 'Фольга Mat (срібна)'
    w.save(m)
    s_ = st({'MinSheetsPerType': 0, 'TolPartsMax': 4, 'DebossMode': 'Разом із деталями без Debossing'}, export_pdf=False)
    pp = resolve_parameters({}, s_)
    pp['_Norms'] = read_norms(NF)
    bad = [x[0] for x in selfcheck.run(str(m), str(T / 'sch334.xlsx'), str(NF), pp, s_) if x[2] != 'OK']
    return 'V21' in bad and 'V45' in bad, bad
safe('Самоперевірка', 'v3.3.4: V21 ловить прибраний «Деб:», V45 — неправильний колір фольги в легенді', mutation_v334)
def child_encoding():
    src = (ROOT / 'tests' / 'run_tests.py').read_text(encoding='utf-8')
    return ("errors='replace'" in src and "PYTHONIOENCODING='utf-8'" in src
            and len(re.findall(r'^for area, name, ok, det in child_suite\(', src, re.M)) == 3
            and not re.search(r'^def parallel_suite', src, re.M)), ''
safe('Код', 'v3.2.1: дочірні тест-скрипти — вивід UTF-8, нечитні байти не валять набір; звіт пишеться навіть при аварії',
     child_encoding)


# ---------------- v3.4.0: масштаб і сучасний інтерфейс ----------------
from src import ui_theme as UI
def ui_scale_logic():
    nan = float('nan')
    cases = {100: 100, '125': 125, '125 %': 125, '90%': 90, 130: 125, 140: 150, 1: 75, 999: 200, 'abc': 100, None: 100,
             nan: 100, '': 100}
    got = {k: UI.normalize_scale(k) for k in cases}
    ok_norm = all(got[k] == v for k, v in cases.items())
    steps = (UI.step_scale(100, 1), UI.step_scale(100, -1), UI.step_scale(200, 1), UI.step_scale(75, -1),
             UI.step_scale(130, 1), UI.step_scale('abc', 1))
    pxs = (UI.px(10, 100), UI.px(10, 150), UI.px(10, 200), UI.px(1, 75), UI.px(0, 150), UI.px(28, 125))
    side = (UI.sidebar_width(200), UI.sidebar_width(200, 800), UI.sidebar_width(100, 1920), UI.sidebar_width(75, 1920))
    ok = (ok_norm and steps == (110, 90, 200, 75, 150, 110) and pxs == (10, 15, 20, 1, 0, 35) and UI.font_pt(150) == 15.0
          and side == (464, 240, 232, 174) and UI.SCALES == tuple(sorted(UI.SCALES)) and 100 in UI.SCALES)
    return ok, (steps, pxs, side)
safe('v3.4.0', 'Масштаб: нормалізація (125 %, «90%», сміття → 100), кроки 75–200 %, пікселі, шрифт, ширина меню на малому екрані',
     ui_scale_logic)
def ui_prefs_logic():
    a = UI.ui_prefs({'scale': '150', 'theme': 'DARK'})
    b = UI.ui_prefs(None)
    c = UI.ui_prefs({'scale': 'x', 'theme': 7})
    d = UI.ui_prefs([1, 2])
    rt = (UI.resolve_theme('system', True), UI.resolve_theme('system', False), UI.resolve_theme('light', True),
          UI.resolve_theme('dark', False), UI.resolve_theme('???', True))
    fam = (UI.pick_family(['Arial', 'segoe ui']), UI.pick_family(['Arial']), UI.pick_family([]))
    dflt = dict(scale=100, theme='system')
    return (a == dict(scale=150, theme='dark') and b == c == d == dflt and rt == ('dark', 'light', 'light', 'dark', 'dark')
            and fam == ('segoe ui', None, None)), (a, rt, fam)
safe('v3.4.0', 'Налаштування інтерфейсу (ключ «ui»): сміття → стандартні; системна тема; вибір шрифту', ui_prefs_logic)
def ui_qss_logic():
    bad = []
    fake = {k: f'/x/{k}.png' for k in UI.INDICATORS}
    for th in ('light', 'dark'):
        pal = UI.COLORS[th]
        for s in UI.SCALES:
            q = UI.build_qss(th, s)
            if ('$' in q or q.count('{') != q.count('}') or f'border-radius: {UI.px(10, s)}px' not in q
                    or pal['accent'] not in q or f'font-size: {round(UI.font_pt(s) * 1.5, 2)}pt' not in q
                    or 'image: url' in q):
                bad.append(f'{th} {s}%')
        if 'image: url("/x/checked.png")' not in UI.build_qss(th, 125, icons=fake) or 'image: url' in UI.build_qss(th, 125, icons={}):
            bad.append(f'{th}: галочки')
    if set(UI.LIGHT) != set(UI.DARK):
        bad.append('набори кольорів тем різні')
    return not bad, bad[:5] or f'{2 * len(UI.SCALES)} таблиць стилів'
safe('v3.4.0', 'Таблиця стилів: усі розміри масштабуються, немає незамінених змінних, дужки збалансовані, галочки — лише з іконками',
     ui_qss_logic)
def ui_contrast():
    def lum(h):
        h = h.lstrip('#')
        r, g, b = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
        return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)
    def cr(a, b):
        return (max(lum(a), lum(b)) + 0.05) / (min(lum(a), lum(b)) + 0.05)
    pairs = [('text', 'bg'), ('text', 'surface'), ('text', 'input_bg'), ('muted', 'bg'), ('muted', 'surface'),
             ('muted', 'surface2'), ('accent_text', 'accent'), ('tab_text', 'accent_soft'), ('accent', 'surface'),
             ('nav_text', 'sidebar'), ('nav_active_text', 'nav_active'), ('nav_text', 'nav_hover'), ('danger', 'surface'),
             ('note', 'surface'), ('note', 'bg'), ('tip_text', 'tip_bg'), ('text', 'accent_soft'),
             ('accent_text', 'accent_hover'), ('accent_text', 'accent_pressed')]
    bad = []
    for th, pal in UI.COLORS.items():
        bad += [f'{th}: {a}/{b} {cr(pal[a], pal[b]):.2f}' for a, b in pairs if cr(pal[a], pal[b]) < 4.5]
        bad += [f'{th}: білий на {k} {cr("#FFFFFF", pal[k]):.2f}' for k in ('ok', 'warn', 'error', 'cancel')
                if cr('#FFFFFF', pal[k]) < 4.5]
    return not bad, bad[:5] or 'контраст ≥ 4,5 : 1 у обох темах'
safe('v3.4.0', 'Контраст кольорів обох тем (текст, підписи, кнопки, меню, вкладки, статуси) не нижчий за 4,5 : 1', ui_contrast)
def gui_v340():
    import ast
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    ok = ('PassThrough' in fn.get('main', '') and "QKeySequence('Ctrl+0')" in src_gui and 'QEvent.Wheel' in fn.get('eventFilter', '')
          and 'zoom_soft' in fn.get('eventFilter', '') and 'setStyleSheet(' not in src_gui.replace('app.setStyleSheet(', '')
          and "data['ui']" in fn.get('save_user', '') and 'if remember' in fn.get('save_user', '')
          and 'self.remember' in fn.get('_load_ui_prefs', '') and 'self.remember' in fn.get('_save_ui_prefs', '')
          and 'set_status(' in fn.get('done', '') and 'set_status(' in fn.get('on_cancelled', '')
          and 'removeEventFilter' in fn.get('closeEvent', '') and 'UI.px(' in fn.get('_dlg_size', ''))
    return ok, sorted(k for k in ('set_ui_scale', 'zoom_soft', 'apply_ui', 'set_ui_theme', '_load_ui_prefs') if k not in fn)
safe('Інтерфейс', 'v3.4.0: дробовий масштаб Windows (PassThrough), Ctrl + / − / 0 / колесо, «ui» у user_settings.json лише при '
     '«Зберігати мої налаштування», кольорові статуси без inline-стилів', gui_v340)
for ga, gn, gok, gd in child_suite('gui_check.py', 'Інтерфейс', 900):
    ck(ga, gn, gok, gd)
# ---------------- v3.5.0: шаблон вхідного файла, нова назва поля, прихована вкладка «Структура даних» ----------------
from engine import input_template as IT
NEW_FOIL_LABEL = 'Мікс деталей з тисненням фольгою і деталей без тиснення фольгою на аркуші'
def tpl_build():
    d = T / 'tpl'
    r1 = IT.build_template(str(d), S0)
    r2 = IT.build_template(str(d), S0)
    mats = S0['foil_materials']
    exp_rows = IT.example_rows(mats)
    wb = load_workbook(r1['xlsx'])
    heads = [c.value for c in wb['Parts'][1]]
    cols = dict(E.COLUMN_DEFAULTS, **S0['columns'])
    parts, p_, iss = read_input(r1['xlsx'], S0)
    colors = {x['_Mat'] for x in parts if x['Foil'] and x['_MatKnown']}          # v3.7.0: колір — окрема колонка
    chk = PC.check_input(r1['xlsx'], S0)
    rows_ws = list(wb[IT.SHEET_ROWS].iter_rows(min_row=2, values_only=True))
    parsed = {r[2]: r for r in wb[IT.SHEET_PARSED].iter_rows(min_row=2, values_only=True)}
    md = Path(r1['md']).read_text(encoding='utf-8')
    codes = {r[2].split(' ', 1)[1]: r[IT.PARSED_HEAD.index('Code')] for r in parsed.values()}
    ok = (r1['xlsx'] != r2['xlsx'] and r1['md'] != r2['md'] and Path(r1['xlsx']).exists() and Path(r1['md']).exists()
          and r1['errors'] == 0 and chk['ok'] and r1['rows'] == len(exp_rows) == len(rows_ws)
          and r1['parts'] == len(parts) == len(exp_rows) - 1
          and wb.sheetnames == ['Parts', IT.SHEET_RULES, IT.SHEET_COLS, IT.SHEET_ROWS, IT.SHEET_PARSED]
          and [cols[k] for k in E.TEMPLATE_FIELDS] == heads and set(mats) <= colors
          and {r[2] for r in rows_ws} <= set(IT.LEVELS) and all(r[4] != '—' for r in rows_ws if r[2] in (IT.WARN, IT.SKIP))
          and codes.get('Фольга: Срібний + __/__') == '00123456' and {'000123', 'AB-2026/17', '52084704'} <= set(codes.values())
          and all(h in md for h in cols.values())
          and all(E.localized_foil_material_label(m, 'uk') in md for m in mats)
          and '# Шаблон вхідного файлу' in md
          and not any(f.name.startswith('.') for f in d.iterdir()))
    return ok, (r1['rows'], r1['parts'], r1['warnings'], r1['infos'], sorted(set(mats) - colors))
safe('v3.5.0', 'Шаблон вхідного файла: два унікальні файли; помилок 0; усі 25 кольорів фольги; усі колонки; рівні рядків узгоджені '
     'з повідомленнями «Перевірки вхідного файла»; Code із нулями; тимчасових файлів не лишилось', tpl_build)
def tpl_custom():
    s = json.loads(json.dumps(S0))
    s['header_row'] = 3
    s['sheets'] = {'parts': 'Деталі'}
    s['columns'] = dict(s['columns'], PartName='Назва деталі', RequiredQty='Тираж')
    s['foil_materials'] = dict(s['foil_materials'], неоновий=['неон'])
    s['parameters'] = dict(s['parameters'], MaxColorsPerSheet=3)                 # параметри вікна шаблон не торкаються
    r = IT.build_template(str(T / 'tpl2'), s)
    parts, p_, iss = read_input(r['xlsx'], s)
    wb = load_workbook(r['xlsx'])
    ws_ = wb['Деталі']
    heads = [c.value for c in ws_[3]]
    errs = []
    for bad in ('', '   ', None):
        try:
            IT.build_template(bad, S0)
            errs.append('без помилки')
        except ValueError:
            pass
    ok = (heads[:2] == ['Назва деталі', 'Тираж'] and ws_['A1'].value is None and len(parts) == r['parts']
          and any(x['_Mat'] == 'неоновий' for x in parts) and not errs and r['errors'] == 0)
    return ok, (heads[:2], r['rows'], errs)
safe('v3.5.0', 'Шаблон за налаштуваннями: лист, рядок заголовків, заголовки колонок і довідник кольорів беруться з settings '
     '(новий колір «неоновий» отримує свій рядок); порожня папка → помилка', tpl_custom)
def label_rename():
    p_ = E.resolve_parameters({}, S)
    names = [r['rule_name'] for r in E.rules(p_, S)]
    txt = ' '.join(r['plain_language'] for r in E.rules(p_, S))
    forb = E.with_overrides(p_, {'FoilNoneMix': 'Заборонено'})
    a, b, n = mk('A', foil='срібна листок'), mk('B', foil='срібна листок 2'), mk('N')
    logic = (E.compatible([a, n], p_), E.compatible([a, n], forb), E.compatible([a, b], forb), E.compatible([n, n], forb))
    sw = E.SWITCH_LABEL['FoilNoneMix']
    c = E.option_conflicts(dict(DEFAULTS, FoilNoneMix='Заборонено'))['values']['FoilClicheMix']
    ok = (E.PARAM_LABELS['FoilNoneMix'] == NEW_FOIL_LABEL and NEW_FOIL_LABEL in names and sw == NEW_FOIL_LABEL
          and 'срібна, золота тощо' not in ' '.join(names) + ' '.join(E.PARAM_LABELS.values())
          and all(NEW_FOIL_LABEL in why for why in c.values()) and NEW_FOIL_LABEL in txt
          and logic == (True, False, True, True))
    return ok, (logic, names[6] if len(names) > 6 else '')
safe('v3.5.0', 'Поле «Мікс деталей з тисненням фольгою і деталей без тиснення фольгою на аркуші»: нова назва скрізь (підпис, правило, '
     'перемикачі, суперечності), логіка сумісності та сама', label_rename)
def gui_v350():
    import ast
    tree = ast.parse(src_gui)
    fn = {n.name: ast.get_source_segment(src_gui, n) for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)}
    ok = ("'Структура даних'" not in src_gui.replace('# ', '') and "self.fields['sheet_parts']" not in src_gui
          and "self.fields['col_'" not in src_gui and "'col_' + k" not in src_gui and 'def save_settings' not in src_gui
          and 'Шаблон вхідного файлу…' in src_gui and 'build_input_template(' in fn.get('export_template', '')
          and "s['header_row'] = int(hr)" in fn.get('collect_settings', '')
          and 'settings.json: ' in fn.get('collect_settings', '') and 'build_template' in (ROOT / 'src' / 'engine_adapter.py').read_text(encoding='utf-8'))
    return ok, sorted(k for k in ('export_template', 'collect_settings') if k not in fn)
safe('Інтерфейс', 'v3.5.0: вкладку «Структура даних» прибрано (поля й кнопка), лист / заголовки колонок — з settings; кнопка '
     '«Шаблон вхідного файлу…»', gui_v350)
# ---------------- v3.6.0: оптимізація без зміни результату, заміри часу етапів ----------------
from engine import timing as TMG


def _ref_classify(types, parts, p):
    """Еталон 3.5.1 (копія) — для перевірки, що _plan_core дає те саме."""
    q = E.printed(types)
    res, soft = {}, []
    for x in parts:
        lo, hi = E.bounds(x, p)
        pr = q[x['PartName']]
        if pr == x['RequiredQty']:
            res[x['PartName']] = 'ok'
        elif E.is_stock(x, p) and pr > x['RequiredQty']:
            res[x['PartName']] = 'stock'
        elif pr > 0 and lo <= pr <= hi:
            soft.append((abs(pr - x['RequiredQty']) / x['RequiredQty'], x['No'], x['PartName']))
        else:
            res[x['PartName']] = 'hard'
    soft.sort()
    for i, (_, _, name) in enumerate(soft):
        res[name] = 'soft' if i < E.deviators_allowed(p) else 'hard'
    return res


def _ref_score(types, parts, p):
    q = E.printed(types)
    cl = _ref_classify(types, parts, p)
    oob = oob_mag = exc = exc_mag = 0
    pen = 0.0
    for x in parts:
        pr = q[x['PartName']]
        lo, hi = E.bounds(x, p)
        if pr == 0 or not lo <= pr <= hi:
            oob += 1
            oob_mag += E.outside(pr, lo, hi) or 1
        elif cl[x['PartName']] == 'hard':
            exc += 1
            exc_mag += abs(pr - x['RequiredQty'])
        pen += abs(pr - x['RequiredQty']) ** E.INTERNAL['PenaltyPower']
    return oob, oob_mag, exc, exc_mag, E.issued_total(types, p), pen


def plan_core_equiv():
    import random
    parts_, p_, _ = read_input(INP, st({'TolPartsMax': 3, 'StockEnabled': 'Так',
                                        'StockParts': [DEMO_PARTS[0]['PartName']]}))
    p_['_Norms'] = read_norms(NF)
    rnd = random.Random(36)
    names = [x['PartName'] for x in parts_]
    bad = 0
    for _ in range(300):
        ts = []
        for _k in range(rnd.randint(1, 6)):
            cnt = {n: rnd.randint(1, 5) for n in rnd.sample(names, rnd.randint(1, 6))}
            ts.append({'Counts': cnt, 'NumSheets': rnd.randint(1, 30000), 'ColorCount': rnd.randint(1, 7)})
        for q in (p_, E.with_overrides(p_, {'TolPartsMax': rnd.randint(0, 25)})):
            if (E.classify(ts, parts_, q) != _ref_classify(ts, parts_, q)
                    or E.plan_score(ts, parts_, q) != _ref_score(ts, parts_, q)):
                bad += 1
    return bad == 0, f'розбіжностей: {bad} з 600'
safe('v3.6.0', 'Один прохід classify + plan_score (_plan_core) = результату 3.5.1 на 600 випадкових планах '
     '(зокрема з деталями на склад і різним N)', plan_core_equiv)


def fc_mode_fast():
    vals = list(E.FC_MODES) + ['Заборонено', 'Дозволено', '2', 'різні елементи фольги', 'сміття']
    got = [E.fc_mode({'FoilClicheMix': v}) for v in vals]
    exp = []
    for v in vals:
        try:
            exp.append(E.foil_cliche_mode(v))
        except ValueError:
            exp.append(E.FC_ANY)
    return got == exp, got
safe('v3.6.0', 'fc_mode: швидкий шлях для канонічних значень = повному розбору для всіх значень', fc_mode_fast)


def build_type_cache_ref():
    parts_, p_, _ = read_input(fx('btc', [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan')]), st({'MinSheetsPerType': 0}))
    E._CACHE.clear()
    E.build_type(parts_, p_)
    vals = list(E._CACHE.values())
    q = E.with_overrides(p_, {'MinSheetsPerType': 5000})
    a = E.build_type(parts_, q)[0]
    E._CACHE.clear()
    b = E.build_type(parts_, q)[0]
    E._CACHE.clear()
    return (len(vals) == 1 and vals[0][0] is p_ and a == b and a['NumSheets'] >= 5000), (a or {}).get('NumSheets')
safe('v3.6.0', 'Кеш build_type тримає посилання на параметри: id(p) не може дістатися іншому набору параметрів', build_type_cache_ref)


def build_type_same():
    """build_type з пропуском однакових складів = повний перебір (вимикаємо пропуск через копію функції)."""
    import types as _types
    src = Path(E.__file__).read_text(encoding='utf-8')
    body = src[src.index('def build_type(group, p):'):src.index('def printed(types):')]
    body = body.replace('                    if sig in seen:', '                    if False:')
    ns = dict(vars(E))
    exec(body, ns)
    full = ns['build_type']
    out = []
    for f_ in (INP, ROOT / 'tests' / 'benchmarks' / 'B4_foil_14.xlsx'):
        parts_, p_, _ = read_input(f_, S)
        p_['_Norms'] = read_norms(NF)
        p_['_ShortFoil'] = E.short_foil_elements(parts_, p_)
        for g in [parts_[i:i + 3] for i in range(0, min(len(parts_), 12), 3)] + [[x] for x in parts_[:6]]:
            E._CACHE.clear()
            a = E.build_type(g, p_)
            E._CACHE.clear()
            ns['_CACHE'].clear()
            b = full(g, p_)
            out.append(a == b)
    E._CACHE.clear()
    return all(out), f'груп: {len(out)}, однакових: {sum(out)}'
safe('v3.6.0', 'build_type: пропуск повторного складу дає ту саму розкладку, що повний перебір', build_type_same)


def timing_unit():
    t = TMG.Timer()
    TMG.activate(t)
    try:
        with TMG.stage('A'):
            with TMG.stage('B') as b:
                t.solver_call(True, False, 1.0, 2.0)
                b['count'] = 3
            with TMG.stage('skip', detail=False):
                t.solver_call(False, True, 0.5, 1.0)
            t.absorb(dict(solver_calls=2, limit_hit=1, proven=1, det=1.0, solver_wall=0.5, cpu=1.5, wall=2.0))
    finally:
        TMG.activate(None)
    rows = {r['stage']: r for r in t.rows}
    tab = t.table()
    ok = (set(rows) == {'A', 'B'} and rows['A']['solver_calls'] == 4 and rows['B']['solver_calls'] == 1
          and rows['A']['limit_hit'] == 2 and rows['B']['level'] == 1 and rows['B']['count'] == 3
          and rows['A']['cpu'] >= 1.5 and len(tab) == 2 and len(tab[0]) == len(TMG.HEAD) and TMG.current() is None
          and t.top(1)[0][0] == 'A')
    return ok, [r[:8] for r in tab]
safe('v3.6.0', 'Таймер етапів: вкладеність, виклики CP-SAT у всіх відкритих етапах, статистика воркерів, без рядка для '
     'коротких розрахунків', timing_unit)


def timing_output():
    w = load_workbook(main, read_only=True)
    names = w.sheetnames
    rows = list(w['Час етапів'].iter_rows(values_only=True)) if 'Час етапів' in names else []
    w.close()
    tj = json.loads(Path(main).with_suffix('.timing.json').read_text(encoding='utf-8'))
    sm = json.loads(Path(main).with_suffix('.summary.json').read_text(encoding='utf-8'))
    stages = [str(r[0]).strip() for r in rows[1:]]
    need = ['1 Читання входу і норм', '2 Евристика', '3 Точна модель по групах', '9 Варіанти розрахунку',
            '10 Excel-результат', '12 Самоперевірка V01–V54']
    ok = (names[-1] == 'Час етапів' and all(n in stages for n in need) and tj['solver']['solver_calls'] > 0
          and sm.get('timing_top') and sm.get('solver_calls') == tj['solver']['solver_calls']
          and not any('видати' in str(c).lower() for r in rows for c in r))
    return ok, (stages[:6], tj['solver'])
safe('v3.6.0', 'Результат: лист «Час етапів» останнім, .timing.json, «найдовші етапи» в .summary.json; без слова «видати»'
     '', timing_output)


def variants_dedup():
    from engine import variants as VV_
    parts_, p_, _ = read_input(INP, S)
    s_ = json.loads(json.dumps(S))
    s_['solver'] = dict(s_['solver'], deterministic='Так')
    base = dict(parts=parts_, p=p_, settings=s_, warm=None)
    tasks = [dict(base, ov={'TolPartsMax': 5}), dict(base, ov={'TolPartsMax': 5}),
             dict(base, ov={'TolPartsMax': 6}), dict(base, ov=None), dict(base, ov={'TolPartsMax': p_['TolPartsMax']})]
    calls = []
    orig = VV_._run_tasks
    VV_._run_tasks = lambda ts, *a, **k: [calls.append(VV_.task_key(t)) or {'ok': True, 'n': len(calls)} for t in ts]
    try:
        res, reused = VV_._run_unique(tasks, 1, {})
        nd = json.loads(json.dumps(s_))
        nd['solver']['deterministic'] = 'Ні'
        res2, reused2 = VV_._run_unique([dict(t, settings=nd) for t in tasks], 1, {})
    finally:
        VV_._run_tasks = orig
    ok = (len(calls) == 3 + 5 and reused == 2 and res[0] is res[1] and res[3] is res[4] and res[2] is not res[0]
          and reused2 == 0)
    return ok, (len(calls), reused, reused2)
safe('v3.6.0', '«Варіанти»: однакові ефективні параметри рахуються один раз (лише у відтворюваному режимі); '
     'без нього — кожен окремо', variants_dedup)


def light_parallel():
    c = E.solver_config(dict(S, solver=dict(S['solver'], calc_mode='Легкий')))
    return c['scenario_processes'] == 0 and 'послідовно' not in E.MODE_TIPS['Легкий'], c['scenario_processes']
safe('v3.6.0', '«Легкий» режим: варіанти паралельно (авто), як у «Середньому» / «Важкому»', light_parallel)


def with_budget_same():
    p_ = E.resolve_parameters({}, S)
    p_['_Norms'] = read_norms(NF)
    a = E.with_budget(p_, 4)
    b = E.with_overrides(p_, {'TolPartsMax': 4})
    return a == b and a['_Norms'] is p_['_Norms'] and E.with_budget(p_, -2)['TolPartsMax'] == 0, ''
safe('v3.6.0', 'with_budget = with_overrides(TolPartsMax) — норми приладки переносяться', with_budget_same)


# ---------------- v3.6.1: канонічні параметри «Варіантів», без запобіжника реального часу CP-SAT ----------------
def canon_params():
    from engine import variants as VV_
    b7 = ROOT / 'tests' / 'benchmarks' / 'B7_real_20261014.xlsx'
    parts_, p_, _ = read_input(b7, S)
    ek = lambda ov: VV_.effective_params(parts_, p_, ov)
    n = len(parts_)
    ok = (ek({'TolPartsMax': n}) == ek({'TolPartsMax': 10}) == ek({'TolPartsMax': 300})
          and ek({'TolPartsMax': n - 1}) != ek({'TolPartsMax': n})
          and ek({'ToleranceMinusPct': 100}) == ek({'ToleranceMinusPct': 250}) != ek({'ToleranceMinusPct': 30})
          and ek({'StockEnabled': 'Ні', 'StockParts': frozenset({parts_[0]['PartName']})}) == ek(None)
          and ek({'StockEnabled': 'Так', 'StockParts': frozenset({parts_[0]['PartName'], 'Немає такої'})})
          == ek({'StockEnabled': 'Так', 'StockParts': frozenset({parts_[0]['PartName']})})
          and ek({'StockEnabled': 'Так', 'StockParts': frozenset()}) != ek(None)              # «Так» вмикає послаблення
          and ek({'CMYKPantoneMix': 'Дозволено', 'TolerancePlusPct': 20}) == ek({'TolerancePlusPct': 20})   # лише CMYK
          and ek({'BuyFoilCliches': 'Так'}) != ek(None))                                   # послаблення не канонізується
    rows5 = [R('A', 3000, 'Cyan'), R('B', 3000, 'Cyan; 186')]                              # CMYK і Pantone: діє
    pp, qq, _ = read_input(fx('canon_cm', rows5), S)
    ok = ok and VV_.effective_params(pp, qq, {'CMYKPantoneMix': 'Дозволено'}) != VV_.effective_params(pp, qq, None)
    return ok, n
safe('v3.6.1', 'Канонічні параметри: N ≥ кількості деталей, допуск униз ≥ 100 %, склад без галочки, перемикач без впливу на '
     'сумісність — однакові; послаблення і перемикач, що діє, — різні', canon_params)


def canon_equal_results():
    """Канонічно однакові сценарії справді дають однаковий розрахунок (відтворюваний режим)."""
    from engine import variants as VV_
    b7 = ROOT / 'tests' / 'benchmarks' / 'B7_real_20261014.xlsx'
    s_ = st(solver=dict(S['solver'], deterministic='Так', workers=1, scenario_time_limit_sec=2, scenario_phase_b_sec=1))
    parts_, p_, _ = read_input(b7, s_)
    p_['_Norms'] = read_norms(NF)
    out = []
    for a, b in (({'TolPartsMax': 10}, {'TolPartsMax': 300}),
                 ({'TolerancePlusPct': 20}, {'CMYKPantoneMix': 'Дозволено', 'TolerancePlusPct': 20})):
        ra, rb = VV_._eval_one(parts_, p_, s_, a, None), VV_._eval_one(parts_, p_, s_, b, None)
        out.append(all(ra[k] == rb[k] for k in ('s', 'sets', 'printed')))
    return all(out), out
safe('v3.6.1', 'Канонічно однакові сценарії B7 (N 10 / 300; допуск 20 % з міксом CMYK / без) — однаковий розрахунок',
     canon_equal_results)


def search_known_canon():
    from engine import variants as VV_
    b7 = ROOT / 'tests' / 'benchmarks' / 'B7_real_20261014.xlsx'
    parts_, p_, _ = read_input(b7, S)
    n = len(parts_)
    fake = {'ok': True, 's': {'viol': 0, 'types': 1}}
    known = {VV_.effective_params(parts_, p_, {'TolPartsMax': n}): fake}
    calls = []
    orig = VV_._eval_one
    VV_._eval_one = lambda *a, **k: calls.append(a[3]) or {'ok': True, 's': {'viol': 1, 'types': 2}}
    try:
        r = VV_._search(dict(parts=parts_, p=p_, settings=S, warm=None, key='TolPartsMax', lo=0, hi=n + 20,
                             goal='noviol', base_types=2, known=known))
    finally:
        VV_._eval_one = orig
    return (r['found'] is not None and r['reused'] >= 1 and all(c['TolPartsMax'] < n for c in calls)), (r, calls)
safe('v3.6.1', 'Пошук мінімального N бере готовий результат для канонічно того самого значення (N ≥ кількості деталей)',
     search_known_canon)


def det_no_wall_cap():
    from ortools.sat.python import cp_model as _cm
    sv = _cm.CpSolver()
    cpsat_solver.configure(sv, {'_Det': True}, 2, 5)
    a = (sv.parameters.max_deterministic_time, sv.parameters.max_time_in_seconds)
    cpsat_solver.configure(sv, {'_Det': True, '_DetCap': 120}, 2, 5)
    b = sv.parameters.max_time_in_seconds
    cpsat_solver.configure(sv, {'_Det': False}, 2, 5)
    c = sv.parameters.max_time_in_seconds
    cfg = E.solver_config(S)
    errs = []
    for bad in (-1, 0.5, 'abc', 100000):
        try:
            E.solver_config(dict(S, solver=dict(S['solver'], det_wall_cap_sec=bad)))
        except ValueError:
            errs.append(bad)
    ok = (a == (5.0, 1e9) and b == 120 and c == 5 and cfg['det_wall_cap_sec'] == 0 and len(errs) == 4
          and S0['solver'].get('det_wall_cap_sec') == 0)
    return ok, (a, b, c, errs)
safe('v3.6.1', 'Відтворюваний режим: CP-SAT без запобіжника реального часу (стандартно); det_wall_cap_sec > 0 повертає його; '
     'неправильне значення → помилка', det_no_wall_cap)


def milp_timing():
    t = TMG.Timer()
    TMG.activate(t)
    try:
        with TMG.stage('M'):
            TMG.milp_call(True, True, 5.0)
            TMG.milp_call(False, False, 0.1)
    finally:
        TMG.activate(None)
    r = t.rows[0]
    tab = t.table()[0]
    return (r['milp_calls'] == 2 and r['wall_cap'] == 1 and r['limit_hit'] == 1 and r['solver_wall'] == 0
            and tab[TMG.HEAD.index('Викликів PuLP (HiGHS / CBC)')] == 2), tab[:10]
safe('v3.6.1', 'Заміри: виклики PuLP/HiGHS/CBC рахуються окремо; дійшов до ліміту у відтворюваному режимі — «запобіжник»',
     milp_timing)


# ---------------- v3.6.2: порадник «що прибере тип» на OR-Tools CP-SAT (детермінований ліміт) ----------------
def _adv_parts(rows, prm):
    s_ = st(dict({'MinSheetsPerType': 0, 'TolerancePlusPct': 0, 'ToleranceMinusPct': 0}, **prm))
    parts_, p_, _ = read_input(fx('adv%d' % len(results), rows), s_)
    p_['_Det'] = True
    return parts_, p_, s_
def advisor_cpsat_soft():
    parts_, p_, _ = _adv_parts([R('A', 2000, 'Cyan'), R('B', 4000, 'Cyan'), R('C', 1000, 'Cyan')], {'TolPartsMax': 3})
    a = cpsat_solver.solve_group(parts_, p_, 1, 3, None, None, 2, soft='over')
    b = cpsat_solver.solve_group(parts_, p_, 1, 3, None, None, 2, soft='under')
    by = {x['PartName']: x for x in parts_}
    ok = True
    for r, side in ((a, 'over'), (b, 'under')):
        pr = E.printed(r['types'] or [])
        ok = ok and r['state'] == 'optimal' and r['k'] == 1 and all(E.validate_type(t, by, p_) for t in r['types'])
        for x in parts_:
            o, u = r['dev'].get(x['PartName'], (0, 0))
            lo, hi = E.bounds(x, p_)
            ok = ok and lo - u <= pr[x['PartName']] <= hi + o and (o == 0 if side == 'under' else u == 0) \
                and (o, u) == (max(0, pr[x['PartName']] - hi), max(0, lo - pr[x['PartName']]))   # поступка = факт
    # мінімальні поступки: один тип на 21 позицію — 2004 / 4008 / 1002 (надлишок) і 1998 / 3996 / 999 (недодрук)
    ok = ok and dict(E.printed(a['types'])) == {'A': 2004, 'B': 4008, 'C': 1002} \
        and dict(E.printed(b['types'])) == {'A': 1998, 'B': 3996, 'C': 999}
    return ok, (a['dev'], b['dev'])
safe('v3.6.2', 'CP-SAT-порадник: м’які межі (лише надлишок / лише недодрук), ≤ k − 1 типів, мінімальні поступки, '
     'усі типи допустимі', advisor_cpsat_soft)
def advisor_cpsat_det():
    parts_, p_, _ = _adv_parts([R(f'L{i}', q, 'Cyan') for i, q in enumerate((2000, 3000, 5600, 5600, 21200, 1600, 1600, 5000))],
                               {'TolPartsMax': 3})
    out = []
    for _ in range(2):
        r = cpsat_solver.solve_group(parts_, p_, 2, 3, None, None, 4, soft='over')
        out.append((r['state'], sorted(r['dev'].items()),
                    sorted((tuple(sorted(t['Counts'].items())), t['NumSheets']) for t in r['types'] or [])))
    return out[0] == out[1] and out[0][0] in ('optimal', 'feasible') and len(out[0][1]) <= 3, out[0][:2]   # ≤ N
safe('v3.6.2', 'CP-SAT-порадник у відтворюваному режимі: два запуски — однакові поради і розкладки', advisor_cpsat_det)
def advisor_text_and_fallback():
    parts_, p_, s_ = _adv_parts([R('A', 2000, 'Cyan'), R('B', 4000, 'Cyan'), R('C', 1000, 'Cyan')], {'TolPartsMax': 3})
    cfg = E.solver_config(dict(s_, solver=dict(s_['solver'], advisor_time_limit_sec=3, workers=2)))
    t1, st1 = E.advisor(parts_, p_, cfg, 2, 1, 'cpsat')
    t2, st2 = E.advisor(parts_, p_, cfg, 2, 1, exact_solver.backends()[-1])         # запасний MILP працює як раніше
    q_, p2, _ = _adv_parts([R('A', 2000, 'Cyan'), R('B', 2000, 'Cyan; 186')], {'TolPartsMax': 2})   # CMYK / Pantone
    t3, st3 = E.advisor(q_, p2, cfg, 2, 1, 'cpsat')
    ok = (st1.get('A') == {'A': [1, None], 'B': [1, None], 'C': [1, None]} and len(st1.get('plan_A') or []) == 1
          and 'Варіант А' in t2 and t3.count('неможливо навіть з поступками') == 2 and not st3)
    return ok, (st1.get('A'), t3[:90])
safe('v3.6.2', 'Порадник: структура порад для «Варіантів» (plan_A, допуски); запасний PuLP працює; несумісні деталі → '
     '«неможливо … (доведено)», а не «ліміт часу»', advisor_text_and_fallback)
def advisor_wired():
    pr = (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8')
    body = pr.split('def advisor(')[1].split('BACKEND_UA =')[0]
    call = pr.split("st4 = TM.stage('4 Порадник")[1].split('st4.__exit__')[0]
    return ("soft=side" in body and "backend == 'cpsat'" in body and "'cpsat' if 'cpsat' in chain" in call), ''
safe('v3.6.2', 'Основний розрахунок викликає порадник на CP-SAT; PuLP/HiGHS/CBC — лише якщо CP-SAT не встановлено',
     advisor_wired)


# ---------------- v3.6.3: спільний N за фактичними деталями з допуском; ліміт «Що заважає»; кеш стандартно вимкнено --------
def _alloc_case():
    p_ = E.resolve_parameters({}, st({'TolPartsMax': 3, 'TolerancePlusPct': 15, 'ToleranceMinusPct': 0}))
    A = [dict(mk('A1', no=1), RequiredQty=1000), dict(mk('A2', no=2), RequiredQty=1100), dict(mk('A3', no=3), RequiredQty=1000)]
    B = [dict(mk('B1', no=4), RequiredQty=1000)]
    T = lambda c, n: {'Counts': c, 'NumSheets': n, 'ColorCount': 1}
    a_full = dict(comp=A, chosen=[T({'A1': 7, 'A2': 7, 'A3': 7}, 160)])              # 1 тип, 3 деталі з допуском
    a_0 = dict(comp=A, chosen=[T({'A1': 10, 'A2': 11}, 100), T({'A3': 21}, 50)])       # 2 типи, 1 деталь з допуском
    b = dict(comp=B, chosen=[T({'B1': 21}, 50)])                                        # точно неможливо: 1 деталь
    return p_, A + B, a_full, a_0, b

def alloc_global_n():
    p_, parts_, a_full, a_0, b = _alloc_case()
    dv = lambda r: sum(1 for x in r['comp'] if E.is_deviation(x, E.printed(r['chosen'])[x['PartName']], p_))
    opts = [[(dv(a_full), 3, a_full), (dv(a_0), 0, a_0)], [(dv(b), 3, b), (dv(b), 0, b)]]
    got = E.allocate_budget(opts, 3, p_)
    plan = [t for r in got for t in r['chosen']]
    cl = E.classify(plan, parts_, p_)
    # 3.6.2: «точно в кількість» вважався безкоштовним для N → вибір a_full + b, фактично 4 деталі з допуском при N = 3
    old = E.classify(a_full['chosen'] + b['chosen'], parts_, p_)
    ok = (got[0] is a_0 and got[1] is b and not any(v == 'hard' for v in cl.values())
          and sum(v == 'hard' for v in old.values()) == 1)
    return ok, (len(plan), sorted(cl.values()))
safe('v3.6.3', 'Спільний N: варіант групи «точно в кількість» витрачає N на свої фактичні деталі з допуском; перевищення N '
     'рахується один раз на замовлення (приклад: 3.6.2 — 2 типи і порушення, 3.6.3 — 3 типи без порушень)', alloc_global_n)

def alloc_types_when_tie():
    p_, parts_, a_full, a_0, b = _alloc_case()
    p2 = E.with_overrides(p_, {'TolPartsMax': 4})                                       # N вистачає на все — менше типів
    got = E.allocate_budget([[(3, 4, a_full), (1, 0, a_0)], [(1, 4, b)]], 4, p2)
    return got[0] is a_full, len(got[0]['chosen'])
safe('v3.6.3', 'Спільний N: якщо N вистачає на повний варіант — вибирається варіант з меншою кількістю типів', alloc_types_when_tie)

def alloc_wired():
    pr = (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8')
    body = pr.split('def compute_plan(')[1].split('def extras(')[0]
    return ('allocate_budget(opts, n_total, p)' in body and 'min(devs_of(r0), 0)' not in body
            and 'if t > n_total' not in body), ''
safe('v3.6.3', 'compute_plan викликає allocate_budget; стару умову «точно в кількість» = 0 з N прибрано', alloc_wired)

def blockers_limit():
    c = {m: E.solver_config(dict(S, solver=dict(S['solver'], calc_mode=m)))['blockers_time_limit_sec']
         for m in ('Легкий', 'Середній', 'Важкий')}
    man = E.solver_config(dict(S, solver=dict(S['solver'], calc_mode='Ручний', blockers_time_limit_sec='45 с')))
    errs = []
    for bad in (0, 601, 'abc'):
        try:
            E.solver_config(dict(S, solver=dict(S['solver'], calc_mode='Ручний', blockers_time_limit_sec=bad)))
        except ValueError:
            errs.append(bad)
    pr = (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8')
    wired = "cfg.get('blockers_time_limit_sec', 10)" in pr and 'min(5, t_alt)' not in pr
    ok = (c == {'Легкий': 4, 'Середній': 10, 'Важкий': 20} and man['blockers_time_limit_sec'] == 45 and len(errs) == 3
          and wired and 'blockers_time_limit_sec' in E.SOLVER_LIMITS and S0['solver'].get('blockers_time_limit_sec') == 10)
    return ok, (c, errs)
safe('v3.6.3', '«Що заважає»: ліміт на перевірку — параметр (Легкий 4 / Середній 10 / Важкий 20 с, Ручний 1–600 с), '
     'а не зашиті 5 с', blockers_limit)

def cache_default_off():
    return (E.SOLVER_DEFAULTS['use_cache'] == 'Ні' and S0['solver']['use_cache'] == 'Ні'), S0['solver']['use_cache']
safe('v3.6.3', '«Кеш розв’язків» стандартно = Ні (однаковий результат на різних ПК без додаткових дій)', cache_default_off)

# ---------------- v3.6.4: «Що заважає» через ядро неможливості CP-SAT ----------------
def _blk_old(comp, p_, k, tl, w):
    """Еталон 3.6.3: дві окремі перевірки на деталь."""
    rows = {}
    for x in comp:
        q = E.with_overrides(p_, {'StockEnabled': 'Так', 'StockParts': frozenset({x['PartName']})})
        a = PL._verdict(cpsat_solver.solve_group(comp, q, k - 1, tl, None, None, w), k)
        rest = [y for y in comp if y is not x]
        b = PL._verdict(cpsat_solver.solve_group(rest, p_, k - 1, tl, None, None, w), k) if rest else PL.NO
        rows[x['PartName']] = (a, b)
    return rows
def blockers_core_equiv():
    out = []
    for name, prm, k in (('blkc1', {'TolPartsMax': 0, 'TolerancePlusPct': 0}, 2),
                         ('blkc2', {'TolPartsMax': 1, 'TolerancePlusPct': 15}, 2)):
        rows = [R(f'L{i}', q, 'Cyan') for i, q in enumerate((2000, 3000, 5600, 5600, 21200, 1600, 1600, 5000))]
        parts_, p_, _ = read_input(fx(name, rows), st(dict({'MinSheetsPerType': 0}, **prm)))
        p_['_Det'] = True
        new, stat = PL.blockers_ex(parts_, p_, k, 3, 2)
        ref = _blk_old(parts_, p_, k, 3, 2)
        same = all(ref[x['PartName']] == (a, b) for x, a, b in new) and len(new) == len(parts_)
        out.append((same, stat['method'], stat['solves']))
    return all(o[0] and o[1] == 'ядро неможливості' and o[2] < 16 for o in out), out
safe('v3.6.4', '«Що заважає» через ядро неможливості = окремим перевіркам 3.6.3 (усі деталі, менше розрахунків CP-SAT)',
     blockers_core_equiv)
def blockers_core_proof():
    rows = [R('A', 21000, 'Cyan'), R('B', 21000, 'Cyan'), R('X', 500, 'Cyan')]
    parts_, p_, _ = read_input(fx('blkp', rows), st({'MinSheetsPerType': 0, 'TolPartsMax': 0, 'TolerancePlusPct': 0}))
    p_['_Det'] = True
    res, stat = PL.blockers_ex(parts_, p_, 2, 5, 2)
    d = {x['PartName']: (a, b) for x, a, b in res}
    free, st2 = PL.blockers_ex(parts_, E.with_overrides(p_, {'TolerancePlusPct': 400, 'TolPartsMax': 3}), 2, 5, 2)
    ok = (d == {'A': (PL.NO, PL.NO), 'B': (PL.NO, PL.NO), 'X': (PL.YES, PL.NO)} and stat['solves'] < 6
          and all(a == b == PL.FREE for _, a, b in free) and st2['solves'] == 1)
    return ok, (d, stat, st2)
safe('v3.6.4', '«Що заважає»: деталі поза ядром — «ні (доведено)» без окремого розрахунку; якщо k − 1 типів можливо '
     'без поступок — одна відповідь «не заважає» для всіх', blockers_core_proof)
def blockers_core_wired():
    pr = (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8')
    cs = (ROOT / 'engine' / 'cpsat_solver.py').read_text(encoding='utf-8')
    return ('POOL.blockers_ex(' in pr and "left -= stat['solves']" in pr and 'SufficientAssumptionsForInfeasibility' in cs
            and 'interleave_search = False' in cs and 'POOL.FREE' in pr), ''
safe('v3.6.4', 'Розрахунок викликає blockers_ex; бюджет «Що заважає» — у розрахунках CP-SAT; ядро — одним потоком без interleave',
     blockers_core_wired)
# ---------------- v3.6.5: вторинні лінійні обмеження моделі CP-SAT ----------------
def _cuts_pair(rows, prm, kmax, lim=8, first=None):
    parts_, p_, _ = read_input(fx('cut%d' % len(results), rows), st(dict({'MinSheetsPerType': 0}, **prm)))
    p_['_Det'] = True
    parts_ = parts_[:first] if first else parts_
    out = []
    for on in (False, True):
        q = dict(p_, _Cuts=on)
        r = cpsat_solver.solve_group(parts_, q, kmax, lim, None, None, 2)
        pr = E.printed(r['types'] or [])
        out.append((r['state'], r['k'], r.get('phase_b_optimal'), r.get('issued'), r.get('excess'),
                    tuple(sorted(pr.items()))))
    return out
def cuts_equivalent():
    """Обмеження логічно випливають з моделі: те саме доведене оптимальне значення з ними і без них."""
    res = []
    rows = [R(f'L{i}', q, 'Cyan') for i, q in enumerate((2000, 3000, 5600, 5600, 21200, 1600, 1600, 5000))]
    a, b = _cuts_pair(rows, {'TolPartsMax': 1, 'TolerancePlusPct': 15}, 2)
    res.append((a[:5] == b[:5] and a[0] == 'optimal' and a[2], a[:5], b[:5]))
    rows3 = [R('A', 3000, 'Cyan'), R('B', 6000, 'Cyan'), R('C', 12000, 'Cyan')]
    a, b = _cuts_pair(rows3, {'TolPartsMax': 0, 'TolerancePlusPct': 0}, 2)
    res.append((a[:5] == b[:5] and a[0] == 'optimal' and a[5] == b[5]
                and dict(a[5]) == {'A': 3000, 'B': 6000, 'C': 12000}, a[:5], b[:5]))
    return all(r[0] for r in res), res
safe('v3.6.5', 'CP-SAT: з вторинними обмеженнями (implied cuts) і без них — той самий доведений оптимум (тип, аркуші, деталі з допуском)',
     cuts_equivalent)
def cuts_infeasible_divisibility():
    """Σ тиражів не ділиться на кількість позицій і допуску немає → точно в кількість неможливо за будь-якої кількості
    типів. Із обмеженням слота (Σ printed = P · Σ n) це доводиться одразу; без нього за короткий ліміт — ні."""
    rows = [R(f'L{i}', q, 'Cyan') for i, q in enumerate((2000, 3000, 5600, 5600, 21200, 1600, 1600, 5000))]
    a, b = _cuts_pair(rows, {'TolPartsMax': 0, 'TolerancePlusPct': 0}, 3, 8)
    return b[0] == 'infeasible' and a[0] in ('infeasible', 'unknown'), (a[0], b[0])
safe('v3.6.5', 'Вторинні обмеження: Σ тиражів не ділиться на кількість позицій і допуску немає — неможливість доводиться (було: «не встановлено»)',
     cuts_infeasible_divisibility)
def cuts_partial_sheet():
    """Неповний аркуш і деталь «на склад»: обмеження слота — нерівність ≤ P·n, оптимум не змінюється."""
    rows = [R('CL', 5600, 'Cyan', None, None, 'срібна НОВЕ', None, None, 2), R('B', 30000, 'Magenta')]
    a, b = _cuts_pair(rows, {'TolPartsMax': 0, 'TolerancePlusPct': 0, 'CMYKPantoneMix': 'Заборонено',
                             'MaxColorsPerSheet': 1, 'AllowPartialSheet': 'Так'}, 2, 10, first=1)
    rows2 = [R('A', 30000, 'Cyan'), R('B', 3000, 'Cyan')]
    c, d = _cuts_pair(rows2, {'TolPartsMax': 0, 'TolerancePlusPct': 0, 'StockEnabled': 'Так', 'StockParts': ['B'],
                              'MaxTypesPerPart': 1}, 1, 10)
    ok = (a[0] == b[0] == 'optimal' and a[1] == b[1] == 1 and a[5] == b[5] == (('CL', 5600),)
          and c[0] == d[0] == 'optimal' and dict(c[5])['A'] == dict(d[5])['A'] == 30000
          and dict(c[5])['B'] >= 3000 and dict(d[5])['B'] >= 3000)
    return ok, (a[:2], b[:2], c[:1], d[:1])
safe('v3.6.5', 'Вторинні обмеження: неповний залишковий аркуш і деталь «на склад» дають допустимий оптимум (як без обмежень)', cuts_partial_sheet)
def i18n_phase1_compat():
    # S0 — сирий settings.json з кодами; S = st() примусово ставить calc_mode='Ручний' і не годиться для порівняння
    legacy = json.loads(json.dumps(S0))
    legacy['parameters'].update({
        'CMYKPantoneMix': 'Заборонено',
        'FoilClicheMix': 'Різні елементи фольги + елементи без фольги',
        'EmbossMode': 'Будь-який мікс',
        'DebossMode': 'Тільки однорідний аркуш',
    })
    legacy['solver'].update({'search_enabled': 'Так', 'calc_mode': 'Середній'})
    p_code = E.resolve_parameters({}, S0)
    p_legacy = E.resolve_parameters({}, legacy)
    c_code = E.solver_config(S0)
    c_legacy = E.solver_config(legacy)
    keys = ('CMYKPantoneMix', 'FoilClicheMix', 'EmbossMode', 'DebossMode')
    ok = all(p_code[k] == p_legacy[k] for k in keys)
    ok = ok and c_code['calc_mode'] == c_legacy['calc_mode'] == 'Середній'
    ok = ok and c_code['search_enabled'] == c_legacy['search_enabled'] == 'Так'
    return ok, ({k: p_code[k] for k in keys},
                c_code['calc_mode'], c_code['search_enabled'])
safe('i18n phase 1', 'Коди settings рівнозначні старим українським значенням і дають ті самі параметри', i18n_phase1_compat)

def i18n_sheet_column_registry():
    old_sheets = dict(
        types='Типи аркушів', schemes='Схеми', matrix='Матриця розподілу',
        summary='Підсумок по деталях', check='Перевірка', selfcheck='Самоперевірка',
        variants='Варіанти розрахунку', problems='Проблеми', parts='Деталі',
        rules='Правила', reserve='Резерв типів', blocking='Блокування груп',
        price='Ціна типів', alts='Альтернативні розкладки', blockers='Що заважає',
    )
    # старі листи — без зміни підписів; нові ключі реєстру (timing, variant_chart) допустимі
    ok = all(E.SHEETS.get(k) == v for k, v in old_sheets.items())
    ok = ok and E.COLUMN_DEFAULTS['FoilColor'] == 'Колір фольги'
    ok = ok and E.COLUMN_DEFAULTS['FoilElement'] == 'Елементи тиснення фольгою'
    ok = ok and E.COLUMN_DEFAULTS['FoilMax'] == 'К-сть елементів тиснення фольгою'
    rule_rows = E.rules(E.resolve_parameters({}, S), S)
    ok = ok and all(r.get('rule_id') and r.get('rule_name') for r in rule_rows)
    ok = ok and any(r['rule_id'] == 'rule.foil_cliche_mix' for r in rule_rows)
    return ok, (E.SHEETS, E.COLUMN_DEFAULTS['FoilColor'], len(rule_rows))
safe('i18n phase 2 registry', 'Назви листів і ключових колонок походять із реєстру без зміни українських підписів', i18n_sheet_column_registry)

def i18n_phase3_metadata():
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    E.add_i18n_metadata(wb)
    sheet_keys, column_keys = E.read_i18n_metadata(wb)
    ws = wb[E.I18N_META_SHEET]
    return (ws.sheet_state == 'hidden'
            and sheet_keys['types'] == 'Типи аркушів'
            and column_keys['FoilColor'] == 'Колір фольги'), (sheet_keys['types'], ws.sheet_state)
safe('i18n phase 3', 'Самоперевірка і порівняння можуть читати приховану машинну карту листів і колонок', i18n_phase3_metadata)

def i18n_phase4_catalog():
    import json
    catalog_path = ROOT / 'locales' / 'uk.json'
    catalog = json.loads(catalog_path.read_text(encoding='utf-8'))
    build_text = (ROOT / 'tools' / 'build_exe.py').read_text(encoding='utf-8')
    ok = catalog['locale'] == 'uk'
    ok = ok and all(catalog['sheets'][k] == E.SHEETS[k] for k in catalog['sheets'])
    ok = ok and all(catalog['columns'][k] == E.COLUMN_DEFAULTS[k] for k in catalog['columns'] if k in E.COLUMN_DEFAULTS)
    ok = ok and catalog['parameter_values']['emb_any'] == E.EMB_LABELS_UK[E.EMB_ANY]
    ok = ok and "'locales'" in build_text
    return ok, (catalog['locale'], len(catalog['sheets']), len(catalog['columns']), len(catalog['rules']))
safe('i18n phase 4', 'Каталог uk.json узгоджений із реєстром і включений у portable build', i18n_phase4_catalog)

def i18n_phase5_language_selection():
    from engine.i18n_keys import available_locales
    locales = {code: label for label, code in available_locales()}
    gui_text = (ROOT / 'src' / 'main_gui.py').read_text(encoding='utf-8')
    defaults = E.default_settings()
    catalog = json.loads((ROOT / 'locales' / 'uk.json').read_text(encoding='utf-8'))
    ok = locales.get('uk') == catalog['name']
    ok = ok and defaults['locale'] == 'uk'
    ok = ok and S0.get('locale') == 'uk'
    ok = ok and 'set_ui_language' in gui_text
    ok = ok and 'language' in gui_text
    ok = ok and "'locale'" in gui_text
    return ok, (locales, defaults['locale'], S0.get('locale'))
safe('i18n phase 5', 'Вибір мови доступний у GUI, settings і user_settings-контракті', i18n_phase5_language_selection)

def cuts_config():
    c0 = E.solver_config(S)
    c1 = E.solver_config(dict(S, solver=dict(S['solver'], implied_cuts='ні')))
    errs = []
    for bad in ('може', 5):
        try:
            E.solver_config(dict(S, solver=dict(S['solver'], implied_cuts=bad)))
        except ValueError:
            errs.append(bad)
    pr = (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8')
    cs = (ROOT / 'engine' / 'cpsat_solver.py').read_text(encoding='utf-8')
    ok = (c0['implied_cuts'] == 'Так' and c1['implied_cuts'] == 'Ні' and len(errs) == 2
          and E.solver_config(S0)['implied_cuts'] == 'Так' and "p['_Cuts'] = cfg.get('implied_cuts') == 'Так'" in pr
          and "p.get('_Cuts', True) and not (soft or blk or base_print)" in cs)
    return ok, (c0['implied_cuts'], c1['implied_cuts'], errs)
safe('v3.6.5', 'implied_cuts: стандартно «Так», «Ні» вимикає; неправильне значення → помилка; підключено в compute_plan', cuts_config)

# ---------------- v3.6.6: огинаючі МакКорміка і межа аркушів по деталі ----------------
def cuts_equivalent_caps():
    """Додаткові нерівності не змінюють доведений оптимум, у тому числі при обмеженні кліше (cap_i < позицій аркуша).
    Єдине дозволене розходження: без нерівностей розв’язувач не встиг за ліміт («unknown»), а з ними — довів «infeasible»."""
    res = []
    rows = [R('F1', 6000, 'Cyan', None, None, 'срібна листок', None, None, 6), R('F2', 15000, 'Cyan', None, None, 'срібна листок'),
            R('P1', 3000, 'Cyan'), R('P2', 9000, 'Cyan'), R('P3', 2000, 'Cyan')]
    rows2 = [R('F1', 2100, 'Cyan', None, None, 'срібна листок', None, None, 6), R('F2', 6300, 'Cyan', None, None, 'срібна листок'),
             R('P1', 4200, 'Cyan'), R('P2', 8400, 'Cyan'), R('P3', 2100, 'Cyan')]            # Σ = 23 100 = 21 · 1 100
    for rw, prm, k in ((rows, {'TolPartsMax': 1, 'TolerancePlusPct': 10, 'FoilClicheMix': E.FC_ANY}, 3),
                       (rows2, {'TolPartsMax': 0, 'TolerancePlusPct': 0, 'FoilClicheMix': E.FC_ANY}, 4),
                       (rows, {'TolPartsMax': 0, 'TolerancePlusPct': 0, 'FoilClicheMix': E.FC_ANY}, 4)):   # Σ не ділиться на 21
        a, b = _cuts_pair(rw, prm, k, 20)
        same = a[0] == b[0] and a[1] == b[1] and a[4] == b[4] and (a[0] == 'infeasible' or (a[2] == b[2] and a[3] == b[3]))
        res.append((same or (a[0] == 'unknown' and b[0] == 'infeasible'), a[:5], b[:5]))
    return all(r[0] for r in res), res
safe('v3.6.6', 'CP-SAT: огинаючі МакКорміка і межа «cap_i · Σn ≥ lo_i» не змінюють оптимум (деталі з обмеженням кліше, N = 0 і N = 1)',
     cuts_equivalent_caps)
def cuts_wired_366():
    cs = (ROOT / 'engine' / 'cpsat_solver.py').read_text(encoding='utf-8')
    body = cs.split("if p.get('_Cuts', True) and not (soft or blk or base_print):")[1].split("lim = int(p.get('MaxTypesPerPart')")[0]
    return ("z[i, k] <= cp_ * n[k]" in body and "z[i, k] <= U * c[i, k]" in body
            and "z[i, k] >= cp_ * n[k] + U * c[i, k] - cp_ * U" in body and "cp_ * sum(n) >= bnd[x['PartName']][0]" in body), ''
safe('v3.6.6', 'Нерівності МакКорміка діють лише в основній моделі (не в порадниці, «Що заважає» і доуточненні)', cuts_wired_366)

# ---------------- v3.6.7: попередження про неоднозначні роздільники фарб; діагностика фази B ----------------
def ambiguous_colors():
    rows = [R('A', 100, 'Cyan / Magenta'), R('B', 100, 'Cyan і Magenta; Black'), R('C', 100, 'PMS 186 & 485'),
            R('D', 100, 'Cyan; Magenta'), R('E', 100, 'Pantone Rhodamine Red; Black'), R('F', 100, 'Біла; Black')]
    parts_, p_, iss = read_input(fx('amb', rows), S)
    msg = [str(i[2]) for i in iss if 'роздільники фарб' in str(i[2])]
    by = {x['PartName']: x for x in parts_}
    ok = (len(msg) == 1 and '(рядки: 2, 3, 4)' in msg[0] and len(by['A']['Colors']) == 1 and len(by['B']['Colors']) == 2
          and len(by['D']['Colors']) == 2)                         # розбір НЕ змінився — лише попередження
    chk = PC.check_input(str(fx('amb2', rows)), S)
    rows_chk = sorted({r[1] for r in chk['rows'] if 'роздільники фарб' in str(r[3])})
    return ok and chk['ok'], (msg, rows_chk)
safe('v3.6.7', 'Фарби з «/», «&», «і», «and» між назвами — попередження з номерами рядків; розбір фарб не змінено', ambiguous_colors)
def reserve_phase_b():
    s_ = st({'MinSheetsPerType': 0}, solver=dict(S['solver'], group_time_limit_sec=8))
    r = run_processing(str(ROOT / 'tests' / 'benchmarks' / 'B1_labels_8.xlsx'), str(NF), str(T / 'phb'), s_)
    w = load_workbook(r, data_only=True)
    hd = [c.value for c in w['Резерв типів'][1]]
    rows = [dict(zip(hd, x)) for x in w['Резерв типів'].iter_rows(min_row=2, values_only=True)]
    need = ('Фаза B CP-SAT: ціль', 'Фаза B CP-SAT: нижня межа', 'Фаза B CP-SAT: розрив')
    ok = all(h in hd for h in need) and check_of(r)['Самоперевірка'].startswith('OK')
    for x in rows:
        o, b = x[need[0]], x[need[1]]
        if o != '—':
            ok = ok and isinstance(o, (int, float)) and isinstance(b, (int, float)) and b <= o + 1e-6 \
                and str(x[need[2]]).endswith('%')
    return ok, [(x[need[0]], x[need[1]], x[need[2]]) for x in rows]
safe('v3.6.7', '«Резерв типів»: ціль, нижня межа і розрив фази B CP-SAT (межа ≤ цілі); самоперевірка OK', reserve_phase_b)
# ---------------- v3.7.0: фольга — колір і елемент окремими колонками ----------------
from tests import foil_columns_check as FCC
for _a, _n, _ok, _d in FCC.run_all(ROOT, T / 'foil370'):
    ck(_a, _n, _ok, _d)
# ---------------- v3.10.0: ліміт кліше конгреву і закупівля кліше конгреву ----------------
from tests import emboss_cliche_check as ECC
for _a, _n, _ok, _d in ECC.run_all(ROOT, T / 'emb310'):
    ck(_a, _n, _ok, _d)
# ---------------- Stage 6: English GUI / Excel / PDF / input template ----------------
from tests import i18n_check as I18NC
for _a, _n, _ok, _d in I18NC.run_all(ROOT, T / 'i18n6'):
    ck(_a, _n, _ok, _d)
# ---------------- Stage 8: SMB auto-update / portable installer ----------------
from tests import update_check as UPDATEC
for _a, _n, _ok, _d in UPDATEC.run_all(ROOT, T / 'update'):
    ck(_a, _n, _ok, _d)
# ---------------- code / BAT ----------------
import py_compile
for f in list((ROOT / 'engine').glob('*.py')) + list((ROOT / 'src').glob('*.py')):
    safe('Код', 'Компіляція ' + f.relative_to(ROOT).as_posix(), lambda f=f: (py_compile.compile(str(f), doraise=True) is not None, ''))
ck('Код', 'Engine не імпортує GUI', all('PySide6' not in f.read_text(encoding='utf-8') for f in (ROOT / 'engine').glob('*.py')))
ck('Код', 'OR-Tools імпортується раніше за PuLP (processor)',
   (ROOT / 'engine' / 'processor.py').read_text(encoding='utf-8').find('from engine import cpsat_solver, exact_solver') > 0)
ck('Код', 'Замовлення 0318/25 прибрано з input і тестів', not (ROOT / 'input' / 'Order_0318-25_Rozkladka.xlsx').exists()
   and '0318' not in (ROOT / 'tests' / 'cancel_check.py').read_text(encoding='utf-8'))
for f in ROOT.rglob('*.bat'):
    b = f.read_bytes()
    low = b.lower()
    ck('BAT', 'Store-Python-safe: ' + f.relative_to(ROOT).as_posix(),
       not b.startswith(b'\xef\xbb\xbf') and all(c < 128 for c in b) and b'activate' not in low and b'collect-all pyside6' not in low)
req = (ROOT / 'requirements.txt').read_text().lower()
ck('BAT', 'requirements: OR-Tools, PuLP, HiGHS, reportlab', all(k in req for k in ('ortools', 'pulp', 'highspy', 'reportlab')))

# ---------------- report ----------------
bad = [r for r in results if r[2] != 'OK']
lines = [f'Print Plan Solver {E.VERSION} — автотести', f'Усього: {len(results)}, OK: {len(results) - len(bad)}, ПОМИЛКА: {len(bad)}', '']
lines += [' | '.join(r) for r in results]
(ROOT / 'tests' / 'last_test_report.txt').write_text('\n'.join(lines), encoding='utf-8')
print('\n'.join(lines[:2]))
for r in bad:
    print('ПОМИЛКА:', ' | '.join(r))
shutil.rmtree(T, ignore_errors=True)
sys.exit(1 if bad else 0)

"""v3.7.0: перевірки нових колонок фольги («Колір фольги» + «Елементи тиснення фольгою»).

Не потребують OR-Tools / PuLP: розрахунок у перевірці рівноцінності — евристикою (точні розв’язувачі вимкнено),
щоб порівняння старого і нового формату не залежало від траєкторії пошуку CP-SAT.
Запуск окремо: python tests/foil_columns_check.py  (код виходу 0 = усе OK). У складі 06_run_tests.bat — через run_all.
"""
from pathlib import Path
import hashlib
import json
import shutil
import sys
import tempfile

HDR_OLD = ['PartName', 'RequiredQty', 'Colors', 'Lacquer_VD', 'Lacquer_UF', 'Foil', 'Embossing', 'Debossing',
           'К-сть елементів тиснення фольгою', 'Code']
HDR_NEW = ['PartName', 'RequiredQty', 'Colors', 'Lacquer_VD', 'Lacquer_UF', 'Колір фольги', 'Елементи тиснення фольгою',
           'Embossing', 'Debossing', 'К-сть елементів тиснення фольгою', 'Code']


def run_all(root, tmp):
    root, tmp = Path(root), Path(tmp)
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    tmp.mkdir(parents=True, exist_ok=True)
    from openpyxl import Workbook, load_workbook
    from engine import processor as E, precheck as PC, foil_convert as FC
    S0 = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
    mats = S0['foil_materials']
    NF = root / 'templates' / 'makeready_norms.xlsx'
    out = []
    A = 'v3.7.0'

    def safe(name, fn):
        try:
            ok, d = fn()
        except Exception as e:
            ok, d = False, f'{type(e).__name__}: {e}'
        out.append((A, name, bool(ok), str(d)[:160]))

    def xl(name, hdr, rows):
        f = tmp / f'{name}.xlsx'
        w = Workbook()
        ws = w.active
        ws.title = 'Parts'
        ws.append(hdr)
        for r in rows:
            ws.append(list(r) + [None] * (len(hdr) - len(r)))
        w.save(f)
        return f

    def st(**kw):
        s = json.loads(json.dumps(S0))
        s['parameters'] = dict(E.DEFAULTS)
        s.update(scenarios=False, export_pdf=False)
        s['solver'] = dict(s.get('solver', {}), enabled=False, calc_mode='Ручний', alt_count=0, blockers_enabled='Ні',
                           price_table=False, scenario_processes=1, use_cache='Ні', lns_time_sec=0)
        s.update(kw)
        return s

    def norm():
        cases = {'Срібний': 'silver', 'срібна фольга': 'silver', 'Silver': 'silver',
                 'Фольга зелена': 'green', 'Рожеве золото': 'rose_gold', 'Gold foil': 'gold', 'Light blue': 'light_blue'}
        got = {c: E.foil_color_norm(c, mats) for c in cases}
        ok = all(g[0] == cases[c] and g[1] and g[2] is None for c, g in got.items())
        m1, k1, l1 = E.foil_color_norm('Срібна матова', mats)
        m2, k2, l2 = E.foil_color_norm('Mat', mats)
        m3, k3, l3 = E.foil_color_norm('срібно-золота', mats)
        ok = ok and (m1, k1, l1) == ('срібна матова', False, ('silver', 'матова')) and (m2, k2, l2) == ('mat', False, None)
        ok = ok and not k3                                    # дефіс не склеює два кольори в один
        legacy = {'срібна': ['срібн', 'silver'], 'золота': ['золот', 'gold']}
        ok = ok and E.foil_color_norm('Silver', legacy)[0] == 'silver'
        ok = ok and E.normalize_foil_materials(legacy) == {'silver': ['срібн', 'silver'], 'gold': ['золот', 'gold']}
        return ok, [(c, g[0]) for c, g in got.items() if g[0] != cases[c]] + [(m1, l1), (m2,), (m3, l3)]
    safe('Нормалізація «Колір фольги»: Срібний / срібна фольга / Silver → срібна; зайві слова й невідомий '
         'колір — окремий матеріал з підказкою', norm)

    def read_new():
        rows = [('A', 3000, 'CMYK', None, None, 'Срібний', '__/__', None, None, 9),
                ('B', 3000, 'CMYK', None, None, 'Silver', '__/__'),
                ('C', 3000, 'CMYK', None, None, 'Золотий', '__/__'),
                ('D', 3000, 'CMYK', None, None, 'срібна фольга'),
                ('E', 3000, 'CMYK', None, None, 'СРІБНИЙ', '__/__  '),
                ('F', 3000, 'CMYK', None, None, None, None, None, None, 5)]
        parts, p, iss = E.read_input(xl('new', HDR_NEW, rows), st())
        by = {x['PartName']: x for x in parts}
        ok = (by['A']['Foil'] == by['B']['Foil'] == by['E']['Foil'] == 'silver __/__' and by['C']['Foil'] == 'gold __/__'
              and by['D']['Foil'] == 'silver' and by['A']['_Mat'] == by['D']['_Mat'] == 'silver' and by['A']['_MatKnown']
              and by['F']['Foil'] is None and by['F']['FoilMax'] is None and by['A']['FoilMax'] == 9
              and by['A']['FoilColor'] == 'Срібний' and by['A']['FoilElement'] == '__/__'
              and E.flow_key(by['A'], E.with_overrides(p, {'FoilClicheMix': E.FC_ONE})) == 'silver __/__'
              and E.flow_key(by['A'], p) == 'silver'
              and not any('старому форматі' in str(i[2]) for i in iss))
        return ok, {k: (x['Foil'], x['_Mat']) for k, x in by.items()}
    safe('Новий формат: елемент-кліше = нормалізований колір + візерунок («Срібний»/«Silver» + «__/__» — один елемент, '
         'золотий «__/__» — інший); ліміт кліше діє', read_new)

    def errors():
        msgs = []
        for name, hdr, rows, need in (
                ('e1', HDR_NEW, [('A', 100, 'CMYK', None, None, None, '__/__')], 'порожня'),
                ('e2', HDR_NEW + ['Foil'], [('A', 100, 'CMYK', None, None, 'Срібний', '__/__', None, None, None, None,
                                             'Срібний __/__')], 'один спосіб'),
                ('e3', [h for h in HDR_NEW if h != 'Колір фольги'], [('A', 100, 'CMYK')], 'немає колонки')):
            f = xl(name, hdr, rows)
            try:
                E.read_input(f, st())
                msgs.append((name, 'без помилки'))
                continue
            except ValueError as e:
                if need not in str(e):
                    msgs.append((name, str(e)[:60]))
            chk = PC.check_input(str(f), st())
            if chk['ok'] or not any(r[0] == PC.ERR for r in chk['rows']):
                msgs.append((name, 'перевірка файла без помилки'))
        return not msgs, msgs
    safe('Помилки: елемент без кольору; у рядку і стара Foil, і нові колонки; колонка елементів без колонки кольору '
         '(read_input і «Перевірити вхідний файл»)', errors)

    def warns():
        rows = [('A', 100, 'CMYK', None, None, 'Срібна матова'), ('B', 100, 'CMYK', None, None, 'Mat'),
                ('C', 100, 'CMYK', None, None, 'Срібна', 'Листок НОВЕ')]
        f = xl('w', HDR_NEW, rows)
        parts, p, iss = E.read_input(f, st())
        by = {x['PartName']: x for x in parts}
        chk = PC.check_input(str(f), st())
        w = {r[1]: r[3] for r in chk['rows'] if r[0] == PC.WARN}
        ok = (by['A']['_Mat'] == 'срібна матова' and not by['A']['_MatKnown'] and by['B']['_Mat'] == 'mat'
              and any('зайві слова «матова»' in str(i[2]) for i in iss) and chk['ok']
              and 'зайві слова' in w.get(2, '') and 'не розпізнано' in w.get(3, '') and 'НОВЕ' in w.get(4, '')
              and E.foil_fill(by['A']) == E.UNKNOWN_FILL
              and E.foil_color_label(by['A']) == 'колір не розпізнано')
        return ok, w
    safe('Попередження: зайві слова в кольорі («Срібна матова» — окремий матеріал), невідомий колір, примітка в елементі',
         warns)

    def aliases():
        hdr = [('FoilColor' if h == 'Колір фольги' else 'FoilElement' if h == 'Елементи тиснення фольгою' else h)
               for h in HDR_NEW]
        parts, p, iss = E.read_input(xl('al', hdr, [('A', 100, 'CMYK', None, None, 'Gold', 'Листок')]), st())
        return parts[0]['Foil'] == 'gold Листок', parts[0]['Foil']
    safe('Заголовки FoilColor / FoilElement (внутрішні ключі, не залежать від мови) приймаються', aliases)

    def legacy():
        rows = [('A', 100, 'CMYK', None, None, 'Срібний __/__'), ('B', 100, 'CMYK', None, None, 'Фольга зелена')]
        parts, p, iss = E.read_input(xl('old', HDR_OLD, rows), st())
        by = {x['PartName']: x for x in parts}
        old_settings = st(foil_materials={
            'срібна': mats['silver'],
            'зелена': mats['green'],
        })
        old_parts, _, _ = E.read_input(xl('old-settings', HDR_OLD, rows), old_settings)
        ok = (by['A']['Foil'] == 'Срібний __/__' and by['A']['_Mat'] == 'silver' and by['B']['_Mat'] == 'green'
              and {x['PartName']: x['_Mat'] for x in old_parts} == {'A': 'silver', 'B': 'green'}
              and by['A']['FoilColor'] is None and any('старому форматі' in str(i[2]) for i in iss))
        return ok, [(x['Foil'], x['_Mat']) for x in parts]
    safe('Старий формат Foil читається як у 3.6.7 (+ інформаційне повідомлення про новий формат)', legacy)

    demo = root / 'input' / 'PrintParts_DEMO.xlsx'

    def convert():
        h0 = hashlib.sha256(demo.read_bytes()).hexdigest()
        r = FC.convert_file(demo, tmp / 'conv', st())
        po, _, _ = E.read_input(demo, st())
        pn, _, iss = E.read_input(r['xlsx'], st())
        old = {x['PartName']: x for x in po}
        new = {x['PartName']: x for x in pn}
        same_mat = all(old[n]['_Mat'] == new[n]['_Mat'] for n in old)
        pairs = {(old[n]['Foil'], new[n]['Foil']) for n in old}
        bij = len(pairs) == len({a for a, _ in pairs}) == len({b for _, b in pairs})
        heads = [c.value for c in load_workbook(r['xlsx'])['Parts'][1]]
        ok = (hashlib.sha256(demo.read_bytes()).hexdigest() == h0 and same_mat and bij and not r['review']
              and 'Колір фольги' in heads and 'Елементи тиснення фольгою' in heads and 'Foil' not in heads
              and not any('старому форматі' in str(i[2]) for i in iss))
        return ok, (r['converted'], sorted(pairs, key=str)[:3])
    safe('Перетворення старого файла (tools/convert_foil_columns.py): вхідний файл не змінено; кольори ті самі; елементи '
         'відповідають один до одного', convert)

    def equivalent():
        r = FC.convert_file(demo, tmp / 'conv2', st())
        s = st()

        def sig(path):
            w = load_workbook(path, data_only=True)
            m = [list(x) for x in w['Матриця розподілу'].iter_rows(values_only=True)]
            sc = [tuple(x[:3]) for x in w['Самоперевірка'].iter_rows(min_row=2, values_only=True)]
            w.close()
            return m, sc
        a = sig(E.run_processing(str(demo), str(NF), str(tmp / 'eq'), s))
        b = sig(E.run_processing(r['xlsx'], str(NF), str(tmp / 'eq'), s))
        v45 = [x for x in b[1] if x[0] == 'V45']
        differences = [(left, right) for left, right in zip(a[1], b[1]) if left != right]
        return (a[0] == b[0] and a[1] == b[1] and v45 and v45[0][2] == 'OK',
                (len(a[0]), differences[:3], v45))
    safe('Старий і перетворений демо-файл дають однаковий план (евристика) і однакову самоперевірку; V45 «Фольга (колір)» OK',
         equivalent)
    return out


if __name__ == '__main__':
    ROOT = Path(__file__).resolve().parents[1]
    sys.path.insert(0, str(ROOT))
    T = Path(tempfile.mkdtemp(prefix='pps_foil370_'))
    try:
        res = run_all(ROOT, T)
    finally:
        shutil.rmtree(T, ignore_errors=True)
    bad = [r for r in res if not r[2]]
    for a, n, ok, d in res:
        print(('OK      ' if ok else 'ПОМИЛКА ') + n + ('' if ok else ' | ' + d))
    print(f'Усього: {len(res)}, OK: {len(res) - len(bad)}, ПОМИЛКА: {len(bad)}')
    sys.exit(1 if bad else 0)

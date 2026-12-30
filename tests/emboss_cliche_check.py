"""v3.10.0: ліміт кліше конгреву («К-сть кліше конгреву») і «Закуповувати додаткові кліше конгреву».

Синтетичні дані. Розрахунок — евристикою (точні розв’язувачі вимкнено), щоб перевірки не залежали від траєкторії CP-SAT.
Запуск окремо: python tests/emboss_cliche_check.py  (код виходу 0 = усе OK). У складі 06_run_tests.bat — через run_all.
"""
from pathlib import Path
import json
import sys
import tempfile

HDR = ['PartName', 'RequiredQty', 'Colors', 'Колір фольги', 'Елементи тиснення фольгою', 'Embossing',
       'К-сть елементів тиснення фольгою', 'К-сть кліше конгреву']


def run_all(root, tmp):
    root, tmp = Path(root), Path(tmp)
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    tmp.mkdir(parents=True, exist_ok=True)
    from openpyxl import Workbook, load_workbook
    from engine import processor as E, precheck as PC, selfcheck as SC, pool as PL
    from engine.i18n_keys import translate_text, available_locales, localized_catalog
    S0 = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
    NF = root / 'templates' / 'makeready_norms.xlsx'
    out = []
    A = 'v3.10.0'

    def safe(name, fn):
        try:
            ok, d = fn()
        except Exception as e:  # noqa: BLE001
            ok, d = False, f'{type(e).__name__}: {e}'
        out.append((A, name, bool(ok), str(d)[:160]))

    def xl(name, rows, hdr=HDR):
        f = tmp / f'{name}.xlsx'
        w = Workbook()
        ws = w.active
        ws.title = 'Parts'
        extra = ['ВД лак 1-ий прогін', 'Lacquer_UF']       # обов’язкові колонки (порожні)
        ws.append(hdr + extra)
        for r in rows:
            ws.append(list(r) + [None] * (len(hdr) - len(r) + len(extra)))
        w.save(f)
        return f

    def st(**params):
        s = json.loads(json.dumps(S0))
        s['parameters'] = dict(E.DEFAULTS, **params)
        s.update(scenarios=False, export_pdf=False)
        s['solver'] = dict(s.get('solver', {}), enabled=False, calc_mode='Ручний', alt_count=0, blockers_enabled='Ні',
                           price_table=False, scenario_processes=1, use_cache='Ні', lns_time_sec=0)
        return s

    def read():
        rows = [('A', 3000, 'CMYK', None, None, 'Конгрев CCR', None, 4),
                ('B', 3000, 'CMYK', None, None, 'Конгрев CCR', None, '3+3'),
                ('C', 3000, 'CMYK', None, None, None, None, 5),            # без конгреву — ігнорується
                ('D', 3000, 'CMYK', None, None, 'Конгрев D', None, 0.6),   # 0 після округлення — без обмеження + INFO
                ('F', 3000, 'CMYK', 'Срібний', '__/__', 'Конгрев CCR', 9, 2)]
        parts, p, iss = E.read_input(xl('read', rows), st())
        by = {x['PartName']: x for x in parts}
        ok = (by['A']['_EmbMax'] == 4 and by['B']['_EmbMax'] == 6 and by['C']['_EmbMax'] is None
              and by['D']['_EmbMax'] is None and any('К-сть кліше конгреву' in str(i[2]) and '0.6' in str(i[2]) for i in iss)
              and p['_HasEmbMax'] and E.part_cap(by['A'], p) == 4 and E.part_cap(by['F'], p) == 2
              and E.part_cap(by['F'], E.with_overrides(p, {'BuyEmbossCliches': 'Так'})) == 9
              and E.part_cap(by['F'], E.with_overrides(p, {'BuyFoilCliches': 'Так'})) == 2
              and E.part_cap(by['F'], E.with_overrides(p, {'BuyFoilCliches': 'Так', 'BuyEmbossCliches': 'Так'})) == 21)
        try:
            E.read_input(xl('neg', [('A', 100, 'CMYK', None, None, 'Конгрев', None, -1)]), st())
            ok = False
        except ValueError as e:
            ok = ok and 'К-сть кліше конгреву' in str(e)
        return ok, {k: (x['_EmbMax'], E.part_cap(x, p)) for k, x in by.items()}
    safe('Колонка «К-сть кліше конгреву»: формат як у фольги («3+3», 0,6 → без обмеження + INFO, від’ємне — помилка); '
         'лише для деталей з конгревом; деталь з фольгою і конгревом — менший ліміт; закупівля знімає лише свій ліміт', read)

    def no_column():
        rows = [('A', 3000, 'CMYK', 'Срібний', '__/__', 'Конгрев', 2)]
        parts, p, _ = E.read_input(xl('nocol', rows, HDR[:-1]), st())
        x = parts[0]
        key_old = PL.group_key([dict(x, _EmbMax=None)])
        return (x['_EmbMax'] is None and not p['_HasEmbMax'] and E.part_cap(x, p) == 2 and PL.group_key([x]) == key_old
                and 'BuyEmbossCliches' not in str(E.scenario_list(p))
                and 'BuyEmbossCliches' in str(E.scenario_list(dict(p, _HasEmbMax=True)))), x['_EmbMax']
    safe('Без колонки — як у 3.9.8: ліміт лише фольги, ключ кешу групи не змінюється, сценарію закупівлі кліше конгреву '
         'у «Варіантах» немає (з’являється, лише коли є ліміт кліше конгреву)', no_column)

    def short():
        # потік 3 позиції: срібний елемент 2 деталі × ліміт конгреву 1 = 2 < 3 → «короткий» лише через конгрев
        rows = [('A', 3000, 'CMYK', 'Срібний', '__/__', 'Конгрев', None, 1),
                ('B', 3000, 'CMYK', 'Срібний', '__/__', 'Конгрев', None, 1)]
        parts, p, _ = E.read_input(xl('short', rows), st(FoilClicheMix=E.FC_ONE))
        a = parts[0]
        q_buy_f = E.with_overrides(p, {'BuyFoilCliches': 'Так'})
        q_buy_e = E.with_overrides(p, {'BuyEmbossCliches': 'Так'})
        q_part = E.with_overrides(p, {'AllowPartialSheet': 'Так'})
        res = (E.short_unplaceable(a, p), E.short_unplaceable(a, q_buy_f), E.short_unplaceable(a, q_buy_e),
               E.short_unplaceable(a, q_part))
        return res == (True, True, False, False), res
    safe('«Короткий» елемент фольги з урахуванням ліміту кліше конгреву: закупівля кліше фольги не допомагає, '
         'закупівля кліше конгреву або неповний аркуш — допомагають', short)

    def precheck():
        f = xl('pc', [('A', 100, 'CMYK', None, None, None, None, 4), ('B', 100, 'CMYK', None, None, 'Конгрев', None, 'abc')])
        chk = PC.check_input(str(f), st())
        info = [r for r in chk['rows'] if r[0] == PC.INFO and 'К-сть кліше конгреву' in str(r[3])]
        err = [r for r in chk['rows'] if r[0] == PC.ERR]
        return bool(info) and bool(err) and not chk['ok'], (len(info), len(err))
    safe('«Перевірити вхідний файл»: число без конгреву — INFO; текст у «К-сть кліше конгреву» — ПОМИЛКА', precheck)

    rows_run = [('E1', 21000, 'CMYK', None, None, 'Конгрев CCR', None, 2),
                ('P1', 30000, 'CMYK'), ('P2', 24000, 'CMYK'), ('P3', 18000, 'CMYK')]
    f_run = xl('run', rows_run)

    def sheet(path, name):
        w = load_workbook(path, data_only=True)
        r = [list(x) for x in w[name].iter_rows(values_only=True)]
        w.close()
        return r

    def run(buy):
        res = E.run_processing(str(f_run), str(NF), str(tmp / f'run_{buy}'), st(BuyEmbossCliches=buy))
        summ = sheet(res, 'Підсумок по деталях')
        h = {v: i for i, v in enumerate(summ[0])}
        e1 = next(r for r in summ[1:] if r[h['Деталь']] == 'E1')
        sc = {r[0]: r[2] for r in sheet(res, 'Самоперевірка')[1:] if r and r[0]}
        tot = [r for r in sheet(res, 'Перевірка') if r and r[0] == 'Докупити кліше конгреву усього, шт']
        return e1[h['Макс. позицій на одному типі']], e1[h['Кліше конгреву (вхід)']], e1[h['Докупити кліше конгреву']], sc, tot

    def run_no_buy():
        mp, have, buy, sc, tot = run('Ні')
        return (mp <= 2 and have == 2 and buy == 0 and sc.get('V55') == 'OK' and sc.get('V56') == 'OK' and tot
                and tot[0][1] == 0), (mp, have, buy, sc.get('V55'), sc.get('V56'), tot)
    safe('Розрахунок без закупівлі: позицій деталі з конгревом на типі ≤ кліше; «Докупити кліше конгреву» = 0; V55, V56 OK',
         run_no_buy)

    def run_buy():
        mp, have, buy, sc, tot = run('Так')
        return (buy == max(0, mp - 2) and sc.get('V55') == 'OK' and sc.get('V56') == 'OK' and tot
                and tot[0][1] == buy), (mp, have, buy, sc.get('V56'), tot)
    safe('Розрахунок із закупівлею: «Докупити кліше конгреву» = макс. позицій − кліше з входу; підсумок «усього»; V56 OK',
         run_buy)

    def alone():
        # деталь сумісна лише сама з собою (Pantone без CMYK, мікс CMYK і Pantone заборонено), ліміт кліше конгреву 4 < 21 — 0 шт, причина на «Проблемах»,
        # окремої групи в «Резерві типів» немає (V28), самоперевірка незалежно підтверджує (V07, V33)
        f = xl('alone', [('V', 15200, '485', None, None, 'Emboss', None, 4),
                         ('P1', 30000, 'CMYK'), ('P2', 24000, 'CMYK')])
        res = E.run_processing(str(f), str(NF), str(tmp / 'alone'), st())
        sc = {r[0]: r[2] for r in sheet(res, 'Самоперевірка')[1:] if r and r[0]}
        pr = [r for r in sheet(res, 'Проблеми') if r and r[1] == 'V' and 'неможливо' in str(r[2])]
        bad = {k: v for k, v in sc.items() if str(k).startswith('V') and v not in ('OK', None)}
        return bool(pr) and 'К-сть кліше конгреву' in str(pr[0][3]) and not bad, (bad, len(pr))
    safe('Деталь без сумісних партнерів з лімітом кліше конгреву < позицій аркуша: 0 шт з причиною, без порожньої групи; '
         'самоперевірка без помилок (V07, V28, V33)', alone)

    def reason():
        p = E.resolve_parameters({}, st(EmbossMode=E.EMB_SAME))
        x = dict(PartName='E', Foil=None, Embossing='Конгрев', _EmbMax=2, _FoilMax=None, Colors=(), BackColors=())
        r1 = E.unplaceable_reason(x, p)
        r2 = E.unplaceable_reason(x, E.with_overrides(p, {'BuyEmbossCliches': 'Так'}))
        return 'К-сть кліше конгреву' in r1 and 'К-сть кліше конгреву' not in r2, r1[:120]
    safe('Причина «неможливо розмістити» називає «К-сть кліше конгреву» і радить закупівлю / режим конгреву', reason)

    def template():
        from engine import input_template as IT
        r = IT.build_template(tmp / 'tpl', st())
        path = r['xlsx'] if isinstance(r, dict) else r
        w = load_workbook(path, data_only=True)
        heads = [c.value for c in next(ws for ws in w.worksheets)[1]]
        names = [ws.title for ws in w.worksheets]
        w.close()
        return 'К-сть кліше конгреву' in [str(h) for h in heads if h] or any('К-сть кліше конгреву' in str(h) for h in heads), \
            (names[:3], [h for h in heads if h][:4])
    safe('Шаблон вхідного файлу містить колонку «К-сть кліше конгреву»', template)

    def i18n():
        bad = []
        keys = [('ui_text', 'Закуповувати додаткові кліше конгреву'), ('excel_text', 'Докупити кліше конгреву'),
                ('excel_text', 'Кліше конгреву (вхід)')]
        msg = ('Деталь може займати не більше 2 позицій на аркуші («К-сть кліше конгреву»), а сумісних деталей, щоб заповнити '
               'решту 19 позицій, немає — увімкніть «Закуповувати додаткові кліше конгреву», змініть «Конгрев на аркуші» '
               'або збільште значення в колонці')
        codes = [code for _, code in available_locales() if code != 'uk']
        for code in codes:
            cat = localized_catalog(code)
            if not (cat.get('columns') or {}).get('EmbossMax'):
                bad.append(f'{code}: columns.EmbossMax')
            for sec, k in keys:
                t = translate_text(code, (sec,), k)
                if t == k:
                    bad.append(f'{code}: {k[:20]}')
            t = translate_text(code, ('common_text',), msg)
            if t == msg or '2' not in t or '19' not in t:
                bad.append(f'{code}: шаблон повідомлення')
            for rid in ('rule.emboss_positions', 'rule.emboss_die_purchase'):
                if not (cat.get('rules') or {}).get(rid) or not (cat.get('rule_descriptions') or {}).get(rid):
                    bad.append(f'{code}: {rid}')
        return not bad, (len(codes), bad[:6])
    safe('Переклади нових текстів (колонка, параметр, лист «Підсумок по деталях», правила, повідомлення) — у всіх мовах',
         i18n)
    return out


if __name__ == '__main__':
    ROOT = Path(__file__).resolve().parents[1]
    res = run_all(ROOT, Path(tempfile.mkdtemp(prefix='pps_emb_')))
    for a, n, ok, d in res:
        print('OK ' if ok else 'ERR', n, '|', d)
    sys.exit(0 if all(r[2] for r in res) else 1)

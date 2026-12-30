"""«Перевірити вхідний файл» (v3.0.5): швидка перевірка без розрахунку — усі помилки й попередження одразу.

Відмінність від read_input: read_input зупиняється на першій помилці, а тут збираються ВСІ рядки з повторами назв,
порожніми / неправильними тиражами, завеликою кількістю фарб тощо. Якщо помилок немає — додаються попередження
самого read_input і короткий підсумок (деталей, тираж, групи сумісних, нижня межа типів).
"""
import re
import regex as uregex
from pathlib import Path
from collections import defaultdict

from openpyxl import load_workbook

ERR, WARN, INFO = 'Помилка', 'Попередження', 'Інфо'
LACQUER_WORDS_DEFAULT = ['лак', 'glossy', 'gloss', 'глянц', 'mat', 'мат', 'soft', 'софт', 'touch', 'uv', 'уф', 'varnish',
                         'lacquer', 'перламут', 'pearl', 'глітер', 'glitter', 'spot', 'спот', 'структур', 'текстур',
                         'sand', 'пісок', 'гліт', 'металік', 'metallic', 'blister', 'блістер', 'праймер', 'primer']
NOTE_RX = uregex.compile(
    r"(?<![\p{L}\p{M}\p{N}\p{Pc}])"
    r"(?:\d{1,2}[./]\d{1,2}[./]\d{2,4}|нов[аеіи]?|new|стар[аеіи]?)"
    r"(?![\p{L}\p{M}\p{N}\p{Pc}])",
    uregex.IGNORECASE,
)


def part_names(path, settings):
    """v3.0.8: назви деталей (PartName, тираж > 0) для переліку «Деталі на склад» у програмі. Без повної перевірки."""
    return [n for n, _ in part_items(path, settings)]


def part_items(path, settings):
    """v3.2.3: [(назва, New Item number або None)] — для переліку «Деталі на склад» (поруч із назвою — новий код).
    v3.2.4: порядок і відбір (порожня назва, тираж 0 — пропускаються) — як у read_input, тому позиція в списку (з 1)
    = № деталі в результаті (#01, #02 …)."""
    from engine import processor as E
    p = Path(str(path or ''))
    if not p.is_file():
        return []
    wb = load_workbook(p, data_only=True, read_only=True)
    try:
        sheet = (settings.get('sheets') or {}).get('parts') or 'Parts'
        if sheet not in wb.sheetnames:
            if len(wb.sheetnames) != 1:
                return []
            sheet = wb.sheetnames[0]
        hr = int(settings.get('header_row', 1) or 1)
        data = list(wb[sheet].iter_rows(min_row=hr, values_only=True))
    finally:
        wb.close()
    if not data:
        return []
    heads = [E.attr_key(E.text(h)) if E.text(h) else None for h in data[0]]
    cols = dict(E.COLUMN_DEFAULTS, **(settings.get('columns') or {}))
    kn, kq = E.attr_key(cols['PartName']), E.attr_key(cols['RequiredQty'])
    ki = E.attr_key(cols.get('NewItem') or E.COLUMN_DEFAULTS['NewItem'])
    if kn not in heads:
        return []
    i_n, i_q = heads.index(kn), heads.index(kq) if kq in heads else None
    i_i = heads.index(ki) if ki in heads else None
    out, seen = [], set()
    for r in data[1:]:
        name = E.text(r[i_n]) if i_n < len(r) else None
        if not name or name in seen:
            continue
        try:
            if i_q is not None and E.number(r[i_q], 'q', True, 0) == 0:
                continue
        except ValueError:
            pass
        item = E.text(r[i_i]) if i_i is not None and i_i < len(r) else None
        if isinstance(item, str) and re.fullmatch(r'\d+\.0', item):      # 5000011679.0 з числової клітинки
            item = item[:-2]
        seen.add(name)
        out.append((name, item))
    return out


def check_input(path, settings):
    """Returns dict(ok, rows=[[рівень, рядок, деталь, повідомлення, що зробити]], summary=str)."""
    from engine import processor as E
    rows = []

    def add(level, rn, part, msg, hint=''):
        rows.append([level, rn, part, msg, hint])

    def done():
        n_err = sum(r[0] == ERR for r in rows)
        n_warn = sum(r[0] == WARN for r in rows)
        rows.sort(key=lambda r: ({ERR: 0, WARN: 1, INFO: 2}[r[0]], r[1] if isinstance(r[1], int) else 0))
        return dict(ok=n_err == 0, rows=rows, errors=n_err, warnings=n_warn,
                    summary=(f'Помилок: {n_err}, попереджень: {n_warn}. ' +
                             ('Файл можна рахувати.' if n_err == 0 else 'Виправте помилки у вхідному файлі перед розрахунком.')))

    try:
        E.check_gui_parameters(settings.get('parameters', {}), settings)
    except Exception as e:
        add(ERR, '', '', f'Параметри програми: {e}', 'Виправте у вкладці «Параметри»')
    p = Path(str(path or ''))
    if not str(path or '').strip() or not p.is_file():
        add(ERR, '', '', 'Вхідний файл не знайдено', 'Виберіть файл кнопкою «Вибрати»')
        return done()
    if p.suffix.lower() not in ('.xlsx', '.xlsm') or p.name.startswith('~$'):
        add(ERR, '', '', 'Підтримуються лише .xlsx / .xlsm (не тимчасові файли ~$…)')
        return done()
    try:
        wb = load_workbook(p, data_only=True, read_only=True)
    except Exception as e:
        add(ERR, '', '', f'Файл не відкривається як Excel: {e}', 'Закрийте файл в Excel або збережіть його як .xlsx')
        return done()
    try:
        sheet = (settings.get('sheets') or {}).get('parts') or 'Parts'
        if sheet not in wb.sheetnames:
            if len(wb.sheetnames) == 1:
                sheet = wb.sheetnames[0]
            else:
                add(ERR, '', '', f'Немає листа «{sheet}». Листи файла: {", ".join(wb.sheetnames)}',
                    'Перейменуйте лист у файлі на «Parts» (назву листа задає settings.json → sheets → parts)')
                return done()
        hr = int(settings.get('header_row', 1) or 1)
        data = list(wb[sheet].iter_rows(min_row=hr, values_only=True))
    finally:
        wb.close()
    if not data:
        add(ERR, '', '', 'Лист порожній')
        return done()
    heads = [E.attr_key(E.text(h)) if E.text(h) else None for h in data[0]]
    cols = dict(E.COLUMN_DEFAULTS, **(settings.get('columns') or {}))
    idx = {}
    for k in E.FIELDS:
        i = E.find_column(k, heads, cols)                 # v3.7.0: заголовок з налаштувань або внутрішній ключ
        if i is not None:
            idx[k] = i
        elif k not in E.OPTIONAL_FIELDS:
            add(ERR, hr, '', f'Немає колонки «{cols.get(k)}»', 'Додайте колонку з таким заголовком (заголовки колонок задає settings.json → columns); зразок — кнопка «Шаблон вхідного файлу…»')
    hdr = lambda k: cols.get(k) or E.COLUMN_DEFAULTS[k]
    if 'FoilElement' in idx and 'FoilColor' not in idx:
        add(ERR, hr, '', f'Є колонка «{hdr("FoilElement")}», але немає «{hdr("FoilColor")}»',
            'Додайте колонку кольору фольги — без кольору елемент тиснення не можна розмістити')
    if any(r[0] == ERR for r in rows):
        return done()
    val = lambda r, k: r[idx[k]] if k in idx and idx[k] < len(r) else None
    maxc = int((settings.get('parameters') or {}).get('MaxColorsPerSheet', E.DEFAULTS['MaxColorsPerSheet']))
    words = [w.lower() for w in (settings.get('lacquer_keywords') or LACQUER_WORDS_DEFAULT)]
    # v3.8.1: вхідні дані не залежать від мови інтерфейсу — додаються ключові слова лаку з усіх мовних пакетів
    try:
        from engine.i18n_keys import available_locales, localized_catalog
        for _, code in available_locales():
            words += [str(w).lower() for w in
                      (localized_catalog(code).get('input_keywords') or {}).get('lacquer', []) if str(w).strip()]
    except Exception:
        pass
    words = list(dict.fromkeys(words))
    mats = E.material_registry(settings)
    names = defaultdict(list)
    n_rows = 0
    for i, r in enumerate(data[1:], hr + 1):
        if all(E.blank(v) for v in r):
            continue
        n_rows += 1
        name = E.text(val(r, 'PartName'))
        if not name:
            add(ERR, i, '', 'Не заповнено назву деталі (PartName)')
            continue
        names[name].append(i)
        q = val(r, 'RequiredQty')
        if E.blank(q):
            add(ERR, i, name, 'Порожній тираж (RequiredQty)', 'Введіть ціле число')
        else:
            try:
                qn = E.number(q, 'тираж', True, 0)
                if qn == 0:
                    add(INFO, i, name, 'Тираж = 0 — рядок буде пропущено')
            except ValueError as e:
                add(ERR, i, name, str(e))
        for key, label in (('Colors', 'Фарби'),):
            face, back, extra = E.split_sides(val(r, key))
            for side, v in (('лице', face), ('зворот', back)):
                n = len(E.parse_colors(v))
                if n > maxc:
                    add(ERR, i, name, f'{label} ({side}): {n} фарб > максимуму {maxc}', 'Деталь не розміститься на жодному аркуші')
        if not E.blank(val(r, 'FoilMax')):
            try:
                E.foil_max(val(r, 'FoilMax'), E.COLUMN_DEFAULTS['FoilMax'])
            except ValueError as e:
                add(ERR, i, name, str(e), 'Очікується число або сума «10+10»')
            if not (E.text(val(r, 'Foil')) or E.text(val(r, 'FoilColor'))):   # v3.0.8: число без фольги не обмежує
                add(INFO, i, name, f'«{E.COLUMN_DEFAULTS["FoilMax"]}» = {val(r, "FoilMax")}, але фольга не вказана — число '
                    'ігнорується і розміщення не обмежує',
                    f'Дій не потрібно; якщо деталь має фольгу — заповніть «{hdr("FoilColor")}»')
        if not E.blank(val(r, 'EmbossMax')):           # v3.10.0: «К-сть кліше конгреву»
            try:
                E.foil_max(val(r, 'EmbossMax'), E.COLUMN_DEFAULTS['EmbossMax'])
            except ValueError as e:
                add(ERR, i, name, str(e), 'Очікується число або сума «10+10»')
            if not E.text(val(r, 'Embossing')):
                add(INFO, i, name, f'«{E.COLUMN_DEFAULTS["EmbossMax"]}» = {val(r, "EmbossMax")}, але конгрев не вказано — число '
                    'ігнорується і розміщення не обмежує',
                    f'Дій не потрібно; якщо деталь має конгрев — заповніть «{hdr("Embossing")}»')
        for key, label, legacy_vd in (
                ('Lacquer_VD', 'ВД лак 1-ий прогін', True),
                ('Lacquer_VD2', 'ВД-лак 2-ий прогін', False),
                ('Lacquer_UF', 'УФ-лак', False)):
            face, back, _ = E.split_sides(val(r, key), vd=legacy_vd)
            for side, v in (('лице', face), ('зворот', back)):
                if v and not any(w in v.lower() for w in words):
                    add(WARN, i, name, f'{label} ({side}): «{v}» не схоже на назву лаку',
                        'Перевірте значення — можливо, це примітка, а не лак (деталі з різними «лаками» не стануть на один аркуш)')
        foil = E.text(val(r, 'Foil'))
        fcol, fel = E.text(val(r, 'FoilColor')), E.text(val(r, 'FoilElement'))
        if (fcol or fel) and foil:                 # v3.7.0
            add(ERR, i, name, f'Заповнено і стару колонку «{hdr("Foil")}», і нові «{hdr("FoilColor")}» / «{hdr("FoilElement")}»',
                'Залиште один спосіб запису фольги (рекомендовано — нові колонки)')
        elif fel and not fcol:
            add(ERR, i, name, f'«{hdr("FoilElement")}» = «{fel}», але «{hdr("FoilColor")}» порожня', 'Вкажіть колір фольги')
        elif fcol:
            for what, v in ((hdr('FoilColor'), fcol), (hdr('FoilElement'), fel)):
                m = NOTE_RX.search(v or '')
                if m:
                    add(WARN, i, name, f'«{what}» = «{v}»: є примітка / дата «{m.group(0)}»',
                        'Однакові елементи з різними примітками вважаються різними кліше — приберіть примітку, якщо кліше те саме')
            mat, known, loose = E.foil_color_norm(fcol, mats)
            if not known:
                if loose:
                    add(WARN, i, name, f'«{hdr("FoilColor")}» = «{fcol}»: схоже на «{loose[0]}», але є зайві слова «{loose[1]}»',
                        f'Залиште в колонці лише колір; візерунок / кліше — у «{hdr("FoilElement")}». Інакше це окремий матеріал «{mat}»')
                else:
                    add(WARN, i, name, f'«{hdr("FoilColor")}» = «{fcol}»: колір не розпізнано',
                        'Додайте ключове слово в settings.json → foil_materials або виправте колір (срібна / золота …)')
        elif foil:
            m = NOTE_RX.search(foil)
            if m:
                add(WARN, i, name, f'Фольга «{foil}»: у назві є примітка / дата «{m.group(0)}»',
                    'Однакові елементи з різними примітками вважаються різними кліше — приберіть примітку, якщо кліше те саме')
            if not E.material_known(foil, mats):
                add(WARN, i, name, f'Фольга «{foil}»: матеріал не розпізнано',
                    'Додайте ключове слово в settings.json → foil_materials або виправте назву')
    for name, rr in names.items():
        if len(rr) > 1:
            add(ERR, rr[1], name, f'Назва повторюється в рядках {", ".join(map(str, rr))}',
                'Об’єднайте рядки в один (сумуйте тираж)')
    if n_rows == 0:
        add(ERR, '', '', 'Немає жодної деталі')
    if any(r[0] == ERR for r in rows):
        return done()
    # no errors found by the scan: the same reading as the calculation (SSOT) + quick summary
    try:
        parts, prm, issues = E.read_input(p, settings)
    except Exception as e:
        add(ERR, '', '', str(e))
        return done()
    own = {(r[1], r[3]) for r in rows}
    for rn, part, msg, hint in issues:
        if 'не розпізнано' in str(msg) and any('не розпізнано' in str(r[3]) for r in rows):
            continue
        if 'зайві слова' in str(msg) and any('зайві слова' in str(r[3]) for r in rows):     # v3.7.0: уже по рядках
            continue
        if (rn, msg) not in own:
            add(INFO, rn, part, msg, hint)
    comps = E.exact_solver.components(parts, prm)
    lb = sum(E.type_lower_bound(c, prm) for c in comps) if len(parts) <= 120 else None
    qty = f'{sum(x["RequiredQty"] for x in parts):,}'.replace(',', ' ')
    add(INFO, '', '', f'Деталей: {len(parts)}, тираж: {qty} шт' +
        f', груп сумісних: {len(comps)}' + (f', типів аркушів не менше: {lb}' if lb is not None else ''),
        'Оцінка за поточними параметрами; точний мінімум — після розрахунку')
    return done()

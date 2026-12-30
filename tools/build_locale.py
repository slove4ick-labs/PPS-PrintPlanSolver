"""v3.9.0: збирання мовних пакетів locales/<код>.json із текстових джерел locales_src/<код>.txt.

    python tools/build_locale.py --master            # записати locales_src/master.txt (нумерований список англійських текстів)
    python tools/build_locale.py es fr ja             # зібрати вибрані мови (без аргументів — усі *.txt)
    python tools/build_locale.py --check              # лише перевірити джерела, нічого не записувати

Формат locales_src/<код>.txt:
    !name=Español                    рідна назва мови (обов'язково)
    !fallback=en                     пакет, з якого беруться неперекладені тексти (стандартно en)
    !pdf_fonts=файл.ttf,жирний.ttf   (необов'язково; файли в templates/fonts)
    !pdf_locale=en                   (необов'язково) мова підписів PDF, якщо шрифти не покривають писемність
    !pdf_shaping_font=файл.otf       (необов'язково) шрифт для HarfBuzz-шейпінгу складних писемностей у PDF (templates/fonts)
    NNN текст                        переклад рядка NNN з master.txt (плейсхолдери {0}, {1} … зберігати)
    @noun форма=текст | форма=текст  множина (noun: position/column/row/flow; форми — категорії CLDR; {count})
Відсутні переклади → беруться з fallback (англійська). Перевірка повноти: tools/i18n_coverage.py.
"""
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / 'locales_src'
OUT = ROOT / 'locales'

GUI_KEYS = [
    'Перевірити оновлення', 'Тема', 'Мова', 'Як у системі', 'Світла', 'Темна', 'Розрахунок', 'Параметри', 'Що змінено',
    'Калькулятор розкладки', 'версія', 'Вхідний Excel', 'Файл норм приладки', 'Папка результату', 'Вибрати',
    'Побудувати план друку', 'Скасувати розрахунок', 'Зупинка…', 'Підсумок останнього розрахунку',
    'Перевірити вхідний файл', 'Застосувати варіант…', 'Порівняти результати…', 'Шаблон вхідного файлу…',
    'Опис умов обробки', 'Відкрити результат', 'Відкрити PDF схем', 'Відкрити output', 'Відкрити logs',
    'Файл налаштувань', 'Журнал', 'Фарби і лаки', 'Фольга і тиснення', 'Тираж, допуск, приладка', 'Розв’язувач і час',
    'Режим розрахунку', 'Орієнтовно', 'Скасувати', 'Так', 'Ні', 'Дозволено', 'Заборонено', 'Легкий', 'Середній',
    'Важкий', 'Ручний', 'Зберігати мої налаштування', 'Відновити налаштування за замовчуванням',
    'Очистити кеш розв’язків', 'Закрити', 'Застосувати вибраний', 'Сценарій', 'Типів', 'Чистих аркушів', 'Порушень',
    'Оцінка', 'Рівень', 'Рядок', 'Деталь', 'Повідомлення', 'Що зробити', 'Потоків на аркуші (довга сторона)',
    'Деталей у потоці (коротка сторона)', 'Мінімум чистих аркушів одного типу', 'Мікс CMYK і Pantone на одному аркуші',
    'Мікс УФ-лаку з деталями без УФ', 'Debossing на аркуші', 'Конгрев на аркуші', 'Допуск угору, %', 'Допуск униз, %',
    'Допуск діє не більше ніж для N деталей', 'Враховувати норми приладки',
    'Закуповувати додаткові кліше тиснення фольгою', 'Неповний залишковий аркуш (порожні позиції)',
    'Деталі на склад: без ліміту допуску вгору', 'Деталі на склад (перелік)', 'Кеш розв’язків', 'Масштаб інтерфейсу',
    'Тільки однорідний аркуш', 'Один елемент + без конгреву', 'Будь-який мікс', 'Разом із деталями без Debossing',
    'У стовпці лише один елемент', 'Один елемент і деталі без фольги', 'Різні елементи фольги + елементи без фольги',
]
COMMON_TEXT_KEYS = [
    'Читання та перевірка даних', 'Резерв типів і порадник', 'Самоперевірка результату', 'Скасовано користувачем.',
    'Розрахунок скасовано', 'Зупинка розрахунку…', 'Є порушення', 'ПОМИЛКА', 'Помилка', 'Попередження',
]
PATTERN_KEYS = [
    'Евристичний пошук: варіант {0}/{1}', 'Точна модель: група {0}/{1} ({2} деталей)',
    'Готово: {0} типів, чистих {1} аркушів, статус: {2}, самоперевірка: {3}',
]
SIMPLE = ['sheets', 'columns', 'parameter_values', 'timing_stages', 'schema_abbreviations', 'foil_material_labels',
          'glossary', 'rules', 'ui']
PDF_SIMPLE = ['title', 'empty', 'note', 'unknown_colour', 'no_foil', 'back', 'front', 'no_inks', 'flows_columns',
              'flows_rows', 'net_sheets', 'partial', 'empty_positions', 'colors', 'aqueous', 'uv']
PDF_EXTRA = {      # uk-ключ → англійський текст (підписи рамок УФ-лаку та примітка у PDF)
    'немає': 'none', 'Синя рамка': 'Blue border', 'суцільна': 'solid', 'пунктирна': 'dashed',
    'подвійна': 'double', 'лише звороту': 'back only', 'обох сторін': 'both sides',
    'позиції незмінні протягом тиражу': 'positions remain fixed throughout the print run',
}
BRIDGE_ALIAS = {'lanes = columns ↓': 'feeds along columns ↓', 'lanes = rows →': 'feeds along rows →'}
BRIDGE_SECTIONS = ['common_text', 'excel_text', 'template_text', 'variant_text', 'ui_text', 'pdf_text_fragments', 'excel_text_fragments',
                   'ui_text_fragments', 'gui_text_fragments']
# Приклади кольорів фольги у шаблоні — це ВХІДНІ дані: програма впізнає їх за ключовими словами мов, а не за відображуваним
# текстом. Тому ці приклади лишаються англійськими (не перекладаються), доки для мови немає списку foil_material_keywords.
# УВАГА: id у master.txt не можна зсувати — такі пункти лишаються в master, але пропускаються під час збирання пакета.
TEMPLATE_INPUT_COLOURS = {'Holographic', 'White foil', 'Amber foil', 'Grey', 'Gold foil'}
RULE_TEXT_WORDS = {'Sheet:': 'sheet', 'Input columns:': 'columns', 'Active settings:': 'active'}
PLURAL_NOUNS = ['position', 'column', 'row', 'flow']


def load(name):
    return json.loads((OUT / f'{name}.json').read_text(encoding='utf-8'))


def build_master():
    """[{'id': 1, 'en': 'Text', 'targets': [(kind, section, key)]}] — унікальні англійські тексти."""
    en, uk = load('en'), load('uk')
    items, index = [], {}

    def add(text, target):
        if not isinstance(text, str) or not text.strip():
            return
        if text not in index:
            index[text] = {'id': len(items) + 1, 'en': text, 'targets': []}
            items.append(index[text])
        index[text]['targets'].append(target)

    for sec in SIMPLE:
        for key, val in en[sec].items():
            add(val, ('dict', sec, key))
    for key in PDF_SIMPLE:
        add(en['pdf'][key], ('dict', 'pdf', key))
    for i, val in enumerate(en['pdf']['legend']):
        add(val, ('list', 'pdf', 'legend', i))
    for word in RULE_TEXT_WORDS:
        add(word, ('rule_word', RULE_TEXT_WORDS[word]))
    for key in GUI_KEYS:
        add(en['ui_text'][key], ('dict', 'ui_text', key))
        # Так / Ні / режими також використовуються як точні тексти Excel
    for key in COMMON_TEXT_KEYS:
        add(en['common_text'][key], ('dict', 'common_text', key))
    patterns = {src: tgt for src, tgt in en['common_patterns']}
    for key in PATTERN_KEYS:
        add(patterns[key], ('pattern', 'common_patterns', key))
    for key, val in PDF_EXTRA.items():
        add(val, ('dict', 'pdf_text_fragments', key))
    add('fill: {0}', ('pattern', 'common_patterns', 'заливка: {0}'))
    core_count = len(items)
    # ---- рівень 2 (необов'язковий): решта коротких текстів екранних форм і тексти результуючих книг Excel ----
    for key, val in en['ui_text'].items():
        if len(key) <= 45:
            add(val, ('dict', 'ui_text', key))
    for key, val in en['excel_text'].items():
        add(val, ('dict', 'excel_text', key))
    tier2_end = len(items)
    # ---- рівень 3 (необов'язковий): довгі тексти — підказки форм, описи правил, шаблон вхідного файла ----
    for key, val in en['ui_text'].items():
        if len(key) > 45 and '{' not in key:
            add(val, ('dict', 'ui_text', key))
    for key, val in en['rule_descriptions'].items():
        add(val, ('dict', 'rule_descriptions', key))
    for key, vals in en['template_column_guide'].items():
        for i, val in enumerate(vals):
            add(val, ('listn', 'template_column_guide', key, i, len(vals)))
    for key, val in en['template_text'].items():
        add(val, ('dict', 'template_text', key))
    for key, val in en['template_values'].items():
        add(val, ('dict', 'template_values', key))
    tier3_end = len(items)
    # ---- рівень 4: рядки екранних форм, які ще лишались англійською (заморожений перелік locales_src/gui_extra.json) ----
    extra_path = SRC / 'gui_extra.json'
    if extra_path.is_file():
        for entry in json.loads(extra_path.read_text(encoding='utf-8')):
            add(entry['en'], ('dict', 'ui_text', entry['key']))
    tier4_end = len(items)
    # ---- рівень 5: службові тексти результуючих книг Excel, шаблони повідомлень, фрагменти, тексти варіантів ----
    # Додається ЛИШЕ в кінець (id попередніх рівнів не зсуваються). Англійські значення, що збігаються з уже наявними
    # пунктами, не створюють нових id — лише додають цілі переклад (dedupe за англійським текстом).
    en_ref = load('en')
    for sec in ('common_text', 'variant_text', 'template', 'excel_text_fragments', 'ui_text_fragments', 'gui_text_fragments',
                'pdf_text_fragments', 'template_text_fragments'):
        for key, val in en_ref.get(sec, {}).items():
            add(val, ('dict', sec, key))
    for src_text, tgt_text in en_ref.get('common_patterns', []):
        add(tgt_text, ('pattern', 'common_patterns', src_text))
    for i, it in enumerate(items):
        it['tier'] = 1 if i < core_count else 2 if i < tier2_end else 3 if i < tier3_end else 4 if i < tier4_end else 5
    return _freeze_ids(items)


def _read_master_ids():
    """{англійський текст: id} з наявного locales_src/master.txt (порожньо, якщо файла немає)."""
    path = SRC / 'master.txt'
    out = {}
    if not path.is_file():
        return out
    for line in path.read_text(encoding='utf-8').splitlines():
        m = re.match(r'^(\d+)\t(.*)$', line)
        if m:
            out.setdefault(m.group(2).replace('\\n', '\n'), int(m.group(1)))
    return out


def _freeze_ids(items):
    """v3.10.0: нумерація master.txt — лише дописування. Текст, що вже є в master.txt, зберігає свій id (і рівень);
    новий текст (з будь-якої секції, навіть рівня 1–4) отримує наступний вільний id у кінці — рівень 6 (необов’язковий:
    бракуючий переклад береться з fallback). Без цього новий рядок у ui_text / excel_text зсунув би id усіх наступних
    текстів і зламав би переклади всіх мов."""
    frozen = _read_master_ids()
    if not frozen:
        return items
    nxt = max(frozen.values()) + 1
    fresh = []
    for it in items:
        if it['en'] in frozen:
            it['id'] = frozen[it['en']]
        else:
            fresh.append(it)
    for it in fresh:
        it['id'], it['tier'] = nxt, 6
        nxt += 1
    return sorted(items, key=lambda it: it['id'])


def parse_source(path):
    meta, tr, plural = {}, {}, {}
    for n, raw in enumerate(path.read_text(encoding='utf-8').splitlines(), 1):
        line = raw.rstrip('\n')
        if not line.strip() or line.lstrip().startswith('#'):
            continue
        if line.startswith('!'):
            k, _, v = line[1:].partition('=')
            meta[k.strip()] = v.strip()
        elif line.startswith('@'):
            noun, _, rest = line[1:].partition(' ')
            forms = {}
            for part in rest.split(' | '):
                cat, _, text = part.partition('=')
                forms[cat.strip()] = text.strip()
            plural[noun.strip()] = forms
        else:
            m = re.match(r'^(\d+)\s(.*)$', line)
            if not m:
                raise ValueError(f'{path.name}:{n}: невірний рядок: {line[:60]!r}')
            tr[int(m.group(1))] = m.group(2).replace('\\n', '\n')
    return meta, tr, plural


def placeholders(text):
    return sorted(re.findall(r'\{[^{}]*\}', text))


def _copy_as_is(text):
    """Тексти без літер (лише плейсхолдери й розділові знаки) та 1–2-символьні латинські позначки (A, B) не перекладаються."""
    bare = re.sub(r'\{\d+\}', '', text)
    if not re.search(r'[A-Za-z\u00C0-\u024F]', bare):
        return True
    return len(text.strip()) <= 2 and text.strip().isascii()


def build_one(code, check_only=False):
    from babel import Locale
    meta, tr, plural = parse_source(SRC / f'{code}.txt')
    for suffix in ('long', 'gui', 'svc', 'svc2', 'ext'):   # ext (v3.10.0) — тексти рівня 6 (нові після 3.9.8)     # довгі тексти (3), рядки форм (4), службові тексти Excel (2, 5; svc2 — продовження) — окремі файли
        extra = SRC / f'{code}.{suffix}.txt'
        if extra.is_file():
            _, tr_extra, _ = parse_source(extra)
            tr.update(tr_extra)
    master = build_master()
    if 'name' not in meta:
        raise ValueError(f'{code}: немає !name')
    fallback = meta.get('fallback', 'en')
    cat = {'locale': code, 'name': meta['name'], 'catalog_role': 'reference', 'fallback': fallback}
    if meta.get('pdf_fonts'):
        reg, _, bold = meta['pdf_fonts'].partition(',')
        cat['pdf_fonts'] = {'regular': reg.strip(), 'bold': (bold or reg).strip()}
    if meta.get('pdf_locale'):
        cat['pdf_locale'] = meta['pdf_locale']
    if meta.get('pdf_shaping_font'):                # v3.9.6: шрифт OpenType для HarfBuzz-шейпінгу (деванагарі, бенгалі, телугу, тамільська, тайська)
        cat['pdf_shaping_font'] = meta['pdf_shaping_font']
    if meta.get('lacquer_keywords'):                # ключові слова лаку (початки слів, нижній регістр) — для перевірки вхідного файла
        cat['input_keywords'] = {'lacquer': [w.strip() for w in meta['lacquer_keywords'].split(',') if w.strip()]}
    problems, missing = [], []
    out = {}
    rule_words = {}
    for it in master:
        text = tr.get(it['id'])
        if text is None and it.get('tier', 1) >= 2 and _copy_as_is(it['en']):
            text = it['en']                   # роздільники, одно-двосимвольні позначки — без перекладу
        if text is None:
            if it.get('tier', 1) == 1:
                missing.append(it['id'])      # рівень 2+ необов'язковий: бракуючі тексти беруться з fallback
            continue
        if placeholders(text) != placeholders(it['en']):
            problems.append(f"{code}:{it['id']}: плейсхолдери {placeholders(it['en'])} ≠ {placeholders(text)}")
        colour_names = TEMPLATE_INPUT_COLOURS | set(load('en').get('foil_material_labels', {}).values())
        if it.get('tier', 1) >= 2:                    # ведучі/кінцеві пропуски й переноси — як в оригіналі (клей рядків у формах)
            lead = it['en'][:len(it['en']) - len(it['en'].lstrip())]
            trail = it['en'][len(it['en'].rstrip()):]
            text = lead + text.strip() + trail
        for tgt in it['targets']:
            kind = tgt[0]
            if kind == 'dict' and tgt[1] == 'template_values' and it['en'] in colour_names:
                continue                              # приклади кольорів фольги у шаблоні — вхідні дані, не перекладаються
            if kind == 'dict':
                out.setdefault(tgt[1], {})[tgt[2]] = text
            elif kind == 'list':
                lst = out.setdefault(tgt[1], {}).setdefault(tgt[2], [None] * 13)
                lst[tgt[3]] = text
            elif kind == 'listn':
                lst = out.setdefault(tgt[1], {}).setdefault(tgt[2], [None] * tgt[4])
                lst[tgt[3]] = text
            elif kind == 'rule_word':
                rule_words[tgt[1]] = text
            elif kind == 'pattern':
                out.setdefault('_patterns', {})[tgt[2]] = text
    # «англійський міст»: тексти en.json, збіжні з уже перекладеними англійськими рядками, отримують той самий переклад
    def norm(text):
        t = re.sub(r'\s+', ' ', str(text)).strip().rstrip(':').strip().casefold()
        return t.replace('grey', 'gray').replace('colour', 'color')

    bridge = {norm(it['en']): tr[it['id']] for it in master if it['id'] in tr}
    for alias, target in BRIDGE_ALIAS.items():
        if norm(target) in bridge:
            bridge[norm(alias)] = bridge[norm(target)]
    en_cat = load('en')

    def lookup(core):
        n = norm(core)
        if n in bridge and (len(n) >= 3 or n in {'no', 'ok'}):
            return bridge[n]
        parts = re.split(r'( — |; | / )', core)          # складені підписи: «white — no foil»
        if len(parts) > 1:
            done = []
            for i, part in enumerate(parts):
                if i % 2:
                    done.append(part)
                    continue
                hit = lookup(part)
                if hit is None:
                    return None
                done.append(hit)
            return ''.join(done)
        return None

    for sec in BRIDGE_SECTIONS:
        for key, eng in (en_cat.get(sec) or {}).items():
            if not isinstance(eng, str) or key in out.get(sec, {}) or placeholders(eng):
                continue
            m = re.match(r'^(\W*?)([^\s].*?)(\s*:?\s*)$', eng, re.S)
            head, core, tail = (m.group(1), m.group(2), m.group(3)) if m else ('', eng, '')
            hit = lookup(core)
            if hit is None:
                continue
            hit = hit.rstrip(':：') + (tail if ':' in tail else tail.replace(':', ''))
            first = hit.split(' ')[0]
            if core[:1].islower() and hit[:1].isupper() and not (len(first) > 1 and first.isupper()):
                hit = hit[:1].lower() + hit[1:]      # «white — no foil» → слово з малої літери (мови з регістром)
            out.setdefault(sec, {})[key] = head + hit
    # частково перекладені списки (template_column_guide): бракуючі елементи — з en
    en_ref = load('en')
    for sec, mapping in out.items():
        if sec == '_patterns':
            continue
        for key, val in list(mapping.items()):
            if isinstance(val, list) and any(v is None for v in val):
                ref = (en_ref.get(sec) or {}).get(key)
                if isinstance(ref, list) and len(ref) == len(val):
                    mapping[key] = [v if v is not None else ref[i] for i, v in enumerate(val)]
    for key, name in (out.get('template') or {}).items():
        if len(name) > 31 or re.search(r'[\[\]:*?/\\]', name):
            problems.append(f"{code}: назва листа шаблону {key!r} недопустима для Excel: {name!r}")
    names = list((out.get('template') or {}).values())
    if len(set(n.casefold() for n in names)) != len(names):
        problems.append(f'{code}: назви листів шаблону мають бути унікальними')
    if missing and fallback == 'en':
        problems.append(f'{code}: немає перекладів для рядків {missing[:15]}{"…" if len(missing) > 15 else ""} (усього {len(missing)})')
    # plurals
    try:
        expected = set(Locale.parse(code.replace('-', '_')).plural_form.tags) | {'other'}
    except Exception as exc:  # noqa: BLE001
        problems.append(f'{code}: Babel не знає мови: {exc}')
        expected = set()
    pf = {}
    for noun in PLURAL_NOUNS:
        forms = plural.get(noun)
        if not forms and fallback != 'en':
            continue                    # множина успадковується від пакета-джерела
        if not forms:
            problems.append(f'{code}: немає множини @{noun}')
            continue
        if set(forms) != expected:
            problems.append(f'{code}: @{noun} форми {sorted(forms)} ≠ CLDR {sorted(expected)}')
        if any('{count}' not in f for f in forms.values()):
            problems.append(f'{code}: @{noun}: у кожній формі має бути {{count}}')
        pf[noun] = forms
    if problems:
        return None, problems
    for sec, val in out.items():
        if sec == '_patterns':
            continue
        cat[sec] = val
    if pf:
        cat['plural_forms'] = pf
    if len(rule_words) == 3:   # (часткові пакети: лише якщо перекладено всі три слова)
        def glue(word):
            return word if word.endswith(' ') else word + ' '
        cat['rule_text'] = {
            'header': '## {label}\n' + glue(rule_words['sheet']) + '{sheet}\n' + glue(rule_words['columns'])
                      + '{columns}\n{description}',
            'active_settings': '\n' + glue(rule_words['active']) + '{settings}',
        }
    if out.get('_patterns'):
        cat['common_patterns'] = [[k, v] for k, v in out['_patterns'].items()]
    if not check_only:
        (OUT / f'{code}.json').write_text(json.dumps(cat, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    return cat, []


def scan_gui(force=False):
    """Створює locales_src/gui_extra.json — рядки src/main_gui.py, що мають англійський переклад (рівень 4).
    Перелік заморожується (id у master.txt стабільні): повторне збирання — лише з --force."""
    import ast
    path = SRC / 'gui_extra.json'
    if path.is_file() and not force:
        print('gui_extra.json уже існує (використайте --force, щоб перезаписати; id зміняться!)')
        return 0
    sys.path.insert(0, str(ROOT))
    from engine.i18n_keys import translate_text
    cyr = re.compile('[А-Яа-яІіЇїЄєҐґ]')
    tree = ast.parse((ROOT / 'src' / 'main_gui.py').read_text(encoding='utf-8'))
    parent = {c: n for n in ast.walk(tree) for c in ast.iter_child_nodes(n)}
    consts = sorted({n.value for n in ast.walk(tree)
                     if isinstance(n, ast.Constant) and isinstance(n.value, str) and cyr.search(n.value)
                     and not isinstance(parent.get(n), (ast.JoinedStr, ast.Expr))}, key=lambda c: (len(c), c))
    out, seen = [], set()
    for key in consts:
        en = translate_text('en', ('ui_text', 'gui_text'), key)
        if en == key or en in seen or '\\' in key and key.startswith('\\\\'):
            continue
        seen.add(en)
        out.append({'key': key, 'en': en})
    path.write_text(json.dumps(out, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
    print(len(out), 'рядків у gui_extra.json')
    return 0


def main(argv):
    if '--scan-gui' in argv:
        return scan_gui('--force' in argv)
    if '--master' in argv:
        master = build_master()
        lines = [f"{it['id']:03d}\t{it['en'].replace(chr(10), '\\n')}" for it in master]
        firsts = {t: next((x['id'] for x in master if x.get('tier') == t), None) for t in (2, 3)}
        lines.append(f"# рівень 2 починається з {firsts[2]}, рівень 3 — з {firsts[3]}")
        SRC.mkdir(exist_ok=True)
        (SRC / 'master.txt').write_text('\n'.join(lines) + '\n', encoding='utf-8')
        print(len(master), 'рядків у master.txt')
        return 0
    check = '--check' in argv
    codes = [a for a in argv if not a.startswith('--')] or sorted(p.stem for p in SRC.glob('*.txt') if p.stem != 'master' and not p.stem.endswith(('.long', '.gui', '.svc', '.svc2', '.ext')))
    bad = 0
    for code in codes:
        cat, problems = build_one(code, check_only=check)
        print(('OK   ' if not problems else 'FAIL ') + code)
        for p in problems:
            print('   ', p)
            bad += 1
    return 1 if bad else 0


if __name__ == '__main__':
    sys.path.insert(0, str(ROOT))
    sys.exit(main(sys.argv[1:]))

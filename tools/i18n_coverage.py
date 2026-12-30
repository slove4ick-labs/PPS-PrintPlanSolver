"""v3.9.0: покриття мовних пакетів — скільки текстів перекладено власне, а скільки береться з пакета-джерела.

    python tools/i18n_coverage.py            # таблиця в консоль
    python tools/i18n_coverage.py --md       # + записати docs/I18N_COVERAGE.md

Підрахунок по файлах locales/<код>.json (власні записи, без fallback) відносно англійського еталона en.json:
  Ядро     — листи, колонки, значення параметрів, правила, PDF-підписи, кольори фольги, глосарій, множина
  Форми (GUI) — рядки src/main_gui.py (підписи, повідомлення, підказки; перелік locales_src/gui_extra.json)
  Excel     — тексти результуючих книг (excel_text + common_text)
  Довгі     — описи правил, шаблон вхідного файла, підказки (rule_descriptions, template_*, довгі ui_text)
Усе, що не перекладено власне, показується мовою fallback (зазвичай англійською)."""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LOC = ROOT / 'locales'
CORE = ['sheets', 'columns', 'parameter_values', 'rules', 'timing_stages', 'schema_abbreviations',
        'foil_material_labels', 'glossary', 'pdf', 'ui', 'plural_forms']


def count(section_own, section_ref):
    if isinstance(section_ref, dict):
        own = section_own if isinstance(section_own, dict) else {}
        return sum(1 for k in section_ref if k in own), len(section_ref)
    return 0, 0


def _chain(code):
    """Файли ланцюжка fallback (без en): власні записи мови + проміжні пакети (pt-PT → pt-BR)."""
    files, seen = [], set()
    while code and code not in ('en', 'uk') and code not in seen:
        seen.add(code)
        data = json.loads((LOC / f'{code}.json').read_text(encoding='utf-8'))
        files.append(data)
        code = data.get('fallback')
    return files


def _merged_own(code):
    """Власні переклади мови разом із успадкованими від проміжних пакетів (але без англійського еталона)."""
    out = {}
    for data in reversed(_chain(code)):
        for key, value in data.items():
            if isinstance(value, dict):
                out.setdefault(key, {}).update(value)
            elif isinstance(value, list) and key.endswith('_patterns'):
                out[key] = list(value) + list(out.get(key, []))
            else:
                out[key] = value
    return out


def analyze(code, en):
    own = _merged_own(code)
    fb = json.loads((LOC / f'{code}.json').read_text(encoding='utf-8')).get('fallback')
    row = {'code': code, 'name': own.get('name', code), 'fallback': fb or '—', 'pdf': own.get('pdf_locale') or code}
    # власні записи (для пакетів без fallback — усі їхні записи)
    def tot(sections, only_short=False):
        a = b = 0
        for s in sections:
            ref = en.get(s)
            if not isinstance(ref, dict):
                continue
            keys = [k for k in ref if not only_short or len(k) <= 45]
            o = own.get(s) if isinstance(own.get(s), dict) else {}
            a += sum(1 for k in keys if k in o)
            b += len(keys)
        return a, b
    row['core'] = tot(CORE)
    row['ui'] = tot(['ui_text'], only_short=True)
    row['excel'] = tot(['excel_text', 'common_text', 'variant_text', 'excel_text_fragments'])
    pat_en = {src: tgt for src, tgt in (en.get('common_patterns') or [])}
    pat_own = {src: tgt for src, tgt in (own.get('common_patterns') or [])}
    pats_done = sum(1 for k, v in pat_en.items() if k in pat_own and pat_own[k] != v)
    row['excel'] = (row['excel'][0] + pats_done, row['excel'][1] + len(pat_en))
    row['long'] = tot(['rule_descriptions', 'template_text', 'template_column_guide', 'template_values'])
    ui_long = [k for k in en.get('ui_text', {}) if len(k) > 45]
    o = own.get('ui_text') or {}
    row['long'] = (row['long'][0] + sum(1 for k in ui_long if k in o), row['long'][1] + len(ui_long))
    row['patterns'] = len(own.get('common_patterns') or [])
    row['gui'] = _gui_coverage(code)
    return row


def _gui_coverage(code):
    """Частка рядків екранних форм (locales_src/gui_extra.json + довгі підказки), перекладених цією мовою (не збігаються з англійським)."""
    path = ROOT / 'locales_src' / 'gui_extra.json'
    if not path.is_file():
        return (0, 0)
    sys.path.insert(0, str(ROOT))
    from engine.i18n_keys import translate_text
    sections = ('ui_text', 'gui_text')
    items = json.loads(path.read_text(encoding='utf-8'))
    done = sum(1 for e in items if translate_text(code, sections, e['key']) != translate_text('en', sections, e['key']))
    return (done, len(items))


def pct(t):
    return f'{100 * t[0] // t[1]} %' if t[1] else '—'


def main(argv):
    en = json.loads((LOC / 'en.json').read_text(encoding='utf-8'))
    rows = [analyze(p.stem, en) for p in sorted(LOC.glob('*.json')) if p.stem not in ('en', 'uk')]
    lines = ['| Код | Мова | Ядро | Форми (GUI) | Excel | Довгі тексти | Підписи PDF | Fallback |', '|---|---|---|---|---|---|---|---|']
    for r in rows:
        lines.append(f"| {r['code']} | {r['name']} | {pct(r['core'])} | {pct(r['gui'])} | {pct(r['excel'])} | {pct(r['long'])} | "
                     f"{'власна мова' if r['pdf'] == r['code'] else 'англійська'} | {r['fallback']} |")
    text = '\n'.join(lines)
    print(text)
    if '--md' in argv:
        head = ('# Покриття мовних пакетів (v3.9.8)\n\nВідсотки — власні переклади відносно en.json; решта береться з пакета-джерела (fallback). '
                '`uk` — мова-джерело, `en` — еталон.\n\n')
        (ROOT / 'docs' / 'I18N_COVERAGE.md').write_text(head + text + '\n', encoding='utf-8')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))

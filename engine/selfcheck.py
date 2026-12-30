"""Self-check V01–V54: independent recalculation of the saved result workbook.

Uses only: the saved result .xlsx, the input .xlsx (re-read with its own simple parser),
the norms .xlsx, the PDF and the effective parameter values. Does not reuse the solver's own numbers.
"""
import functools
import re, math, unicodedata, hashlib
import regex as re2  # regex module supports Unicode properties like \p{L}
from pathlib import Path
from collections import Counter, defaultdict
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule
from engine.i18n_keys import (SHEET_LABELS_UK, COLUMN_LABELS_UK, read_i18n_metadata,
                              available_locales, localized_columns,
                              localized_foil_material_label)

CMYK = {'cyan', 'magenta', 'yellow', 'black'}
HOMO = str.maketrans('АВСЕНІКМОРТХаеіорсухЅѕЈј', 'ABCEHIKMOPTXaeiopcyxSsJj')
S = dict(types='Типи аркушів', schemes='Схеми', matrix='Матриця розподілу', summary='Підсумок по деталях',
         check='Перевірка', variants='Варіанти розрахунку', problems='Проблеми', parts='Деталі', rules='Правила',
         reserve='Резерв типів')


def _result_maps(workbook):
    sheet_keys, column_keys = read_i18n_metadata(workbook)
    sheets = dict(SHEET_LABELS_UK)
    for key, label in sheet_keys.items():
        sheets[key] = label
    columns = dict(COLUMN_LABELS_UK)
    for key, label in column_keys.items():
        columns[key] = label
    return sheets, columns


def _blank(v):
    return v is None or (isinstance(v, str) and v.strip() in ('', '-', '—'))


def _txt(v):
    return None if _blank(v) else re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(v))).strip()


def _ckey(t):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', t).translate(HOMO)).casefold()


def _mat(f, mats):
    """Власна реалізація (v3.3.0): ключ з початку слова; нерозпізнана назва — окремий колір цілою назвою."""
    if not f:
        return None
    low = re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(f))).strip().casefold()
    for m, ks in mats.items():
        for k in ks:
            k = k.lower()
            i = low.find(k)
            while i >= 0:
                if i == 0 or not (low[i - 1].isalnum() or low[i - 1] in "’'"):
                    return m
                i = low.find(k, i + 1)
    return low


_WB = r'(?<![\p{L}\p{N}\'\'])'


@functools.lru_cache(maxsize=None)
def _rx(pattern):
    return re2.compile(pattern)


def _color_mat(c, mats):
    """Власна реалізація (v3.7.0) колонки «Колір фольги»: колір довідника, лише якщо вся клітинка (без слів
    «фольга / foil») складається зі слів цього кольору; інакше — окремий матеріал цілою назвою."""
    if not c:
        return None
    low = re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(c))).strip().casefold()
    base = re2.sub(_WB + r'(?:фольг\p{L}*|foil\p{L}*|folie\p{L}*|烫金箔|烫金|箔)', ' ', low)
    for m, ks in mats.items():
        rest, hit = base, False
        for k in sorted(ks, key=len, reverse=True):
            escaped = re2.escape(k.lower())
            rest, n = _rx(_WB + escaped + r'[\p{L}\p{N}\'\']*').subn(' ', rest)
            hit = hit or n > 0
        if hit and not re2.sub(r'[^\p{L}\p{N}\'\']+', '', rest):
            return m
    return low


SEP_VD = 'вд лак з друком + вд лак в окремий прогін'
EMPTY_MARK = '○'                                   # v3.0.8: порожня позиція неповного аркуша на листі «Схеми»


def _is_cell(v):
    return isinstance(v, str) and (v.startswith('#') or v.startswith(EMPTY_MARK))
FOILMAX_HDR = 'К-сть елементів тиснення фольгою'
EMBMAX_HDR = 'К-сть кліше конгреву'          # v3.10.0


def _key(v):
    return re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(v)).casefold().translate(HOMO)).strip().casefold()


def _foil_display_options(foil, material, mats):
    from engine.processor import MAT_FILL

    if not foil:
        return []
    known = material in mats
    labels = [
        localized_foil_material_label(material if known else 'unknown', locale)
        for _, locale in available_locales()
    ]
    if known and material not in MAT_FILL:
        labels = [f'{label} (без власної заливки)' for label in labels]
    if known and foil.startswith(material):
        element = foil[len(material):].strip()
        return [
            (f'{label} {element}'.strip(), label)
            for label in labels
        ]
    return [(foil, label) for label in labels]


def _sides(v, vd=False):
    """Own split «лице + зворот» (independent of the engine)."""
    t = _txt(v)
    if t is None:
        return None, None
    if vd and _key(t).startswith(_key(SEP_VD)):         # v3.0.4: ключ теж нормалізований (кирилиця ≠ латиниця після HOMO)
        rest = t[len(SEP_VD):].strip().lstrip('+').strip()
        return t[:len(SEP_VD)], (_txt(rest) if rest else None)
    a, _, b = t.partition('+')
    return _txt(a), _txt(b.replace('+', ';')) if b else None


def _colors(v):
    out = set()
    for t in re.split(r'[;,\n]', str(v or '')):
        if _blank(t):
            continue
        k = _ckey(t)
        out |= CMYK if k == 'cmyk' else {k}
    return out


def _read_input(path, settings, mats, sheet=None):
    from engine import processor as E

    wb = load_workbook(path, data_only=True)
    ws = wb[sheet or settings['sheets']['parts']]
    hr = int(settings.get('header_row', 1))
    hd = [_key(c.value) if not _blank(c.value) else None for c in ws[hr]]
    names = dict({'FoilMax': FOILMAX_HDR, 'EmbossMax': EMBMAX_HDR, 'NewItem': 'New Item number', 'FoilColor': 'Колір фольги',
                  'FoilElement': 'Елементи тиснення фольгою'}, **(settings.get('columns') or {}))

    def pos(k):                          # v3.7.0: заголовок з налаштувань або внутрішній ключ колонки
        candidates = [names.get(k), k] + [
            localized_columns(locale).get(k) for _, locale in available_locales()
        ]
        for h in (_key(v) for v in candidates if v):
            if h in hd:
                return hd.index(h)
        return None
    col = {k: pos(k) for k in ('PartName', 'RequiredQty', 'Colors', 'Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF', 'Foil', 'Embossing',
                               'Debossing', 'FoilMax', 'EmbossMax', 'PartTolPlusPct', 'PartTolMinusPct', 'Code', 'NewItem',
                               'FoilColor', 'FoilElement')}
    val = lambda r, k: r[col[k]] if col[k] is not None else None
    parts, canon = {}, defaultdict(dict)

    def same(kind, v):                   # own normalisation: case, spaces, Cyrillic/Latin look-alikes
        v = _txt(v)
        if v is None:
            return None
        return canon[kind].setdefault(_key(v), v)
    for r in ws.iter_rows(min_row=hr + 1, values_only=True):
        if _blank(val(r, 'PartName')):
            continue
        q = E.number(val(r, 'RequiredQty'), 'RequiredQty', True, 0)
        if q <= 0:
            continue
        cf, cb = _sides(val(r, 'Colors'))
        vf, vb = _sides(val(r, 'Lacquer_VD'), vd=True)
        vf2, vb2 = _sides(val(r, 'Lacquer_VD2'))
        uf_, ub = _sides(val(r, 'Lacquer_UF'))
        fc = same('fcol', val(r, 'FoilColor'))
        if fc:                               # v3.7.0: елемент-кліше = колір довідника + візерунок
            fe = same('fel', val(r, 'FoilElement'))
            mat = _color_mat(fc, mats)
            foil = f'{mat} {fe}' if fe else mat
        else:
            foil = same('foil', val(r, 'Foil'))
            mat = _mat(foil, mats)
        fm = None
        if foil and not _blank(val(r, 'FoilMax')):
            fm = E.foil_max(val(r, 'FoilMax'), 'FoilMax')
        emb = same('emb', val(r, 'Embossing'))
        em = None                            # v3.10.0: ліміт кліше конгреву — лише для деталей з конгревом
        if emb and not _blank(val(r, 'EmbossMax')):
            em = E.foil_max(val(r, 'EmbossMax'), 'EmbossMax')
        tol = {k: (None if _blank(val(r, k)) else E.pct(val(r, k), k))
               for k in ('PartTolPlusPct', 'PartTolMinusPct')}
        back = _colors(cb)
        bvd, bvd2, buf = same('vd', vb), same('vd2', vb2), same('uf', ub)
        parts[_txt(val(r, 'PartName'))] = dict(
            q=q, colors=_colors(cf), back=back, vd=same('vd', vf), vd2=same('vd2', vf2),
            bvd=bvd, bvd2=bvd2, uf=same('uf', uf_), buf=buf,
            has_back=bool(back or bvd or bvd2 or buf), foil=foil, emb=emb,
            deb=same('deb', val(r, 'Debossing')), fmax=fm, emax=em, mat=mat,
            tp=tol['PartTolPlusPct'], tm=tol['PartTolMinusPct'],
            code=_txt(val(r, 'Code')), item=_txt(val(r, 'NewItem')))
    wb.close()
    return parts


def _read_norms(path):
    tab = defaultdict(lambda: defaultdict(list))
    if not path:
        return tab
    wb = load_workbook(path, data_only=True)
    for m, c, u, n, s, a in wb['Norms'].iter_rows(min_row=2, max_col=6, values_only=True):
        if m and not _blank(a) and int(a) == 1:
            tab[int(c)][(m, str(s))].append((int(u), float(n)))
    wb.close()
    return tab


def _emb_ok(embs, p):
    """Own implementation of the 3 emboss modes (labels compared by meaning, not by engine constants)."""
    mode = str(p.get('EmbossMode', '')).lower()
    if 'однорід' in mode:
        return len(embs) <= 1
    if 'один елемент' in mode:
        return len(embs - {None}) <= 1
    return True


def _deb_ok(debs, p):
    if 'однорід' in str(p.get('DebossMode', '')).lower():
        return len(debs) <= 1
    return len(debs - {None}) <= 1


def _side_bad(g, side, p, yes):
    """Rules of one side for a set of parts (own implementation). Returns rule codes that fail."""
    g = g if side == 0 else [x for x in g if x['has_back']]
    if not g:
        return set()
    cols, vdk, vd2k, ufk = (('colors', 'vd', 'vd2', 'uf'), ('back', 'bvd', 'bvd2', 'buf'))[side]
    bad = set()
    vds = {x[vdk] for x in g}
    if side == 0 and yes('VDSeparateMix'):
        vds = {v for v in vds if not (v and _key(v) == _key(SEP_VD))}
    if len(vds) > 1:
        bad.add('vd')
    vd2s = {x[vd2k] for x in g}
    if len(vd2s - {None}) > 1 or (not yes('VDSeparateMix') and len(vd2s) > 1):
        bad.add('vd2')
    uf = {x[ufk] for x in g}
    if len(uf - {None}) > 1 or (not yes('UFNoneMix') and len(uf) > 1):
        bad.add('uf')
    if len(set().union(*(x[cols] for x in g))) > min(p['MaxColorsPerSheet'], 7):
        bad.add('colors')
    sets = [x[cols] for x in g]
    if not yes('CMYKPantoneMix') and any(c and c <= CMYK for c in sets) and any(c - CMYK for c in sets):
        bad.add('cmyk')
    return bad


def _pair_ok(a, b, p, yes):
    """Independent pairwise compatibility (own implementation of the rules)."""
    if _side_bad([a, b], 0, p, yes) or _side_bad([a, b], 1, p, yes):
        return False
    if not yes('BackNoneMix') and a['has_back'] != b['has_back']:
        return False
    if not yes('FoilNoneMix') and (a['foil'] is None) != (b['foil'] is None):
        return False
    if not _emb_ok({a['emb'], b['emb']}, p) or not _deb_ok({a['deb'], b['deb']}, p):
        return False
    if not yes('FoilMaterialMix') and a['mat'] and b['mat'] and a['mat'] != b['mat']:
        return False
    return True


def run(result, inp, norms, p, settings, input_hash=None, pdf=None, variants_json=None):
    from engine import processor as E

    checks = []

    def ck(code, name, ok, detail=''):
        checks.append((code, name, 'OK' if ok else 'ПОМИЛКА', str(detail)[:300]))

    mats = E.material_registry(settings) if settings.get('foil_materials') else {}   # v3.8.1: + ключі мовних пакетів
    R = load_workbook(result, data_only=True)
    S, result_columns = _result_maps(R)
    need = [S[k] for k in ('types', 'schemes', 'matrix', 'summary', 'check', 'problems', 'parts', 'rules')]
    ck('V01', 'Усі листи результату присутні', all(s in R.sheetnames for s in need),
       ', '.join(s for s in need if s not in R.sheetnames))
    parts = _read_input(inp, settings, mats, p.get('_Sheet'))
    buy = p.get('BuyFoilCliches') == 'Так'               # v3.0.8: кліше докуповуються — ліміт позицій не діє
    buy_e = p.get('BuyEmbossCliches') == 'Так'           # v3.10.0: кліше конгреву докуповуються
    for x in parts.values():
        x['fmax_in'] = x['fmax']                         # кліше з вхідного файла (для винятку «короткого» елемента)
        x['emax_in'] = x['emax']
        if buy:
            x['fmax'] = None
        if buy_e:
            x['emax'] = None
        # v3.10.0: спільний ліміт позицій деталі на типі (менший з фольги і конгреву) — для V53 і «коротких» елементів
        x['cap'] = min([v for v in (x['fmax'], x['emax']) if v is not None], default=None)
    allow_empty = p.get('AllowPartialSheet') == 'Так'
    stock = set(p.get('StockParts') or ()) if p.get('StockEnabled') == 'Так' else set()
    tab = _read_norms(norms)
    # v3.0.9: деталі, які НЕЗАЛЕЖНО неможливо розмістити і які engine показав на «Проблемах» — не порушення V07 (їх ловлять V24/V33)
    _fcl = str(p.get('FoilClicheMix', '')).lower()
    _unit = 'mat' if 'крім деталей без фольги' in _fcl else 'foil'
    _cap = defaultdict(int)
    for x in parts.values():
        if x['foil']:
            _lim = [v for v in (x['fmax_in'], x['emax']) if v is not None]       # v3.10.0: + ліміт конгреву
            _cap[x[_unit]] += min([p['PartsPerSheet']] + _lim)
    _short = {e for e, c in _cap.items() if c < p['ShortSide']}
    _cap_now = defaultdict(int)                          # v3.10.0: з урахуванням закупівлі кліше фольги
    for x in parts.values():
        if x['foil']:
            _cap_now[x[_unit]] += min([p['PartsPerSheet']] + [v for v in (x['fmax'], x['emax']) if v is not None])
    _short_now = {e for e, c in _cap_now.items() if c < p['ShortSide']}
    _closed = 'крім деталей без фольги' in _fcl or 'лише один' in _fcl or _fcl == 'заборонено'
    _mc = min(p['MaxColorsPerSheet'], 7)
    _listed = {r[1] for r in R[S['problems']].iter_rows(min_row=2, values_only=True) if r and 'неможливо' in str(r[2])}
    yes_ = lambda k: p[k] == 'Дозволено'

    def _alone_capped(n):
        # v3.10.0: ліміт кліше (фольга / конгрев, з урахуванням закупівлі) < позицій аркуша, неповний аркуш заборонено
        # і жодної сумісної деталі (власна перевірка пар) — аркуш неможливо заповнити
        x = parts[n]
        return (x['cap'] is not None and x['cap'] < p['PartsPerSheet'] and p.get('AllowPartialSheet') != 'Так'
                and not any(_pair_ok(x, y, p, yes_) for m, y in parts.items() if m != n))
    unplaceable = {n for n, x in parts.items() if n in _listed and (
        len(x['colors']) > _mc or len(x['back']) > _mc or _alone_capped(n) or
        (_closed and x['foil'] and x[_unit] in _short_now and p.get('AllowPartialSheet') != 'Так'))}
    tp, tm, maxc, mins = p['TolerancePlusPct'] / 100, p['ToleranceMinusPct'] / 100, p['MaxColorsPerSheet'], p['MinSheetsPerType']
    yes = lambda k: p[k] == 'Дозволено'
    _fc = str(p.get('FoilClicheMix', '')).lower()
    # v3.1.0 (власне тлумачення за змістом назви): 1 — лише один елемент; 2 — один + без фольги;
    # 3 — різні елементи, крім деталей без фольги; 4 — різні + без фольги
    fcm = (3 if 'крім деталей без фольги' in _fc else 1 if ('лише один' in _fc or _fc == 'заборонено')
           else 2 if 'один елемент і деталі без фольги' in _fc else 4)
    use_norms = p['UseMakereadyNorms'] == 'Так' and bool(tab)

    def norm(colors, run_):
        if not use_norms:
            return 0.0
        gs = sorted(c for c in tab if c >= colors) or [max(tab)]
        vals = []
        for steps in tab[gs[0]].values():
            steps = sorted(steps)
            vals.append(next((n for u, n in steps if run_ <= u), steps[-1][1]))
        return max(vals)

    types = {}
    th = [c.value for c in R[S['types']][1]]
    col = {h: i for i, h in enumerate(th)}                 # колонки за назвою — порядок може змінюватися

    def lines(v):
        out = []
        for item in str(v or '').split('\n'):
            m = re.match(r'(.+):(\d+)$', item.strip())
            if m:
                out.append((m.group(1), int(m.group(2))))
        return out
    for r in R[S['types']].iter_rows(min_row=2, values_only=True):
        cnt = {}
        for lab, n_ in lines(r[col['Деталі на аркуші (№ назва:позицій)']]):
            cnt[re.sub(r'^#\d+ ', '', lab)] = n_
        rd = {h: r[i] for h, i in col.items()}
        types[r[0]] = dict(n=rd['Чистих аркушів'], colors=rd['К-сть фарб'], counts=cnt, row=rd,
                           empty=rd.get('Порожніх позицій', 0) or 0,
                           code=lines(rd.get('Code:позицій')), item=lines(rd.get('New Item number:позицій')),
                           parts_lines=lines(r[col['Деталі на аркуші (№ назва:позицій)']]))
    ck('V02', 'Кожен тип: позицій деталей + порожніх = позицій аркуша; порожні — лише якщо дозволено неповний аркуш',
       all(sum(t['counts'].values()) + t['empty'] == p['LongSide'] * p['ShortSide'] and (allow_empty or not t['empty'])
           for t in types.values()), f"неповних: {sum(1 for t in types.values() if t['empty'])}")
    ck('V03', 'Тираж кожного типу ≥ мінімуму', all(t['n'] >= mins for t in types.values()), f'мінімум {mins}')
    am = list(R[S['matrix']].iter_rows(values_only=True))
    hdr = am[0] if am else []
    ck('V04', 'Матриця розподілу = позицій × аркушів',
       all(row[1] == types[row[0]]['n'] and all((row[j] or 0) == types[row[0]]['counts'].get(hdr[j], 0) * row[1]
                                                  for j in range(2, len(hdr))) for row in am[1:]))
    printed = Counter()
    for t in types.values():
        for n, c in t['counts'].items():
            printed[n] += c * t['n']
    PS = {r[2]: r for r in R[S['summary']].iter_rows(min_row=2, values_only=True)}
    ck('V05', 'Усі деталі входу є в підсумку, тиражі збігаються',
       set(PS) == set(parts) and all(PS[n][3] == parts[n]['q'] for n in parts), f'вхід {len(parts)}, підсумок {len(PS)}')
    ck('V06', 'Надруковано = сума по типах', all(PS[n][6] == printed[n] for n in PS))
    bad, zero, devs = [], [n for n in parts if printed[n] == 0], []
    n_allow = int(p.get('TolPartsMax', 0))
    for n, x in parts.items():
        ptp = tp if x['tp'] is None else x['tp'] / 100
        ptm = tm if x['tm'] is None else x['tm'] / 100
        lo, hi = max(1, math.ceil(x['q'] * (1 - ptm) - 1e-9)), math.floor(x['q'] * (1 + ptp) + 1e-9)
        if n in stock:                                   # на склад: угору без обмеження
            hi = float('inf')
        if n in unplaceable and printed[n] == 0:
            continue
        if not lo <= printed[n] <= hi:
            bad.append(f'{n}: {printed[n]} поза {lo}–{hi}')
        elif printed[n] != x['q'] and not (n in stock and printed[n] > x['q']):
            devs.append(n)
    ck('V07', f'Кожна деталь у допуску (+{p["TolerancePlusPct"]:g} % / −{p["ToleranceMinusPct"]:g} %, індивідуальні допуски'
       + (f'; на склад без ліміту вгору: {len(stock & set(parts))}' if stock else '') + ')',
       not bad, '; '.join(bad[:5]))
    ck('V08', 'Відхилення і % відхилення пораховані правильно',
       all(r[7] == r[6] - r[3] and abs(r[8] - (r[6] - r[3]) / r[3]) < 1e-9 for r in PS.values()))
    # v3.0.7: приладка і «видати аркушів» у результат не виводяться — V09 / V10 перевіряють саме це
    banned = ('Приладка, арк.', 'Видати аркушів', 'Норма приладки, %', 'Група колірності норми', 'Очікувано типів',
              'Приладка, аркушів')
    hdrall = {ws_.title: [str(c.value) for c in ws_[1]] for ws_ in R.worksheets}
    bad9 = [f'{s_}: {h}' for s_, hs in hdrall.items() for h in hs if h in banned or h.startswith('Видати')]
    bad9 += [r[0] for r in R[S['check']].iter_rows(min_row=2, values_only=True) if str(r[0]) in banned or str(r[0]).startswith('Видати')]
    bad9 += [f'{ws_.title}!{c.coordinate}' for ws_ in R.worksheets if ws_.title not in (S['rules'], 'Самоперевірка')
             for row in ws_.iter_rows() for c in row if isinstance(c.value, str) and 'видати' in c.value.lower()]
    hidden = [f'{ws_.title}!{k}' for ws_ in R.worksheets for k, d in ws_.column_dimensions.items() if d.hidden]
    ck('V09', 'Колонок і рядків «Приладка» / «Видати аркушів» у результаті немає; прихованих колонок немає',
       not bad9 and not hidden, ', '.join((bad9 + hidden)[:6]))
    sch_txt = ' '.join(str(c.value) for row in R[S['schemes']].iter_rows() for c in row if isinstance(c.value, str))
    ck('V10', 'Схеми (Excel) без «видати … аркушів»; заголовки схем — лише чисті аркуші',
       'видати' not in sch_txt.lower() and all(f"{k} — {t['n']} чистих аркушів" in sch_txt for k, t in types.items()))
    errs = defaultdict(list)
    for k, t in types.items():
        g = [parts[n] for n in t['counts']]
        bk = [x for x in g if x['has_back']]
        nc = max(len(set().union(*(x['colors'] for x in g))), (len(set().union(*(x['back'] for x in bk))) if bk else 0))
        sb = _side_bad(g, 0, p, yes) | _side_bad(g, 1, p, yes)
        if 'colors' in sb or nc != t['colors']:
            errs['V11'].append(k)
        if 'vd' in sb:
            errs['V12'].append(k)
        if 'uf' in sb:
            errs['V13'].append(k)
        if 'cmyk' in sb:
            errs['V14'].append(k)
        if not _deb_ok({x['deb'] for x in g}, p):
            errs['V38'].append(k)
        if any(parts[n]['fmax'] is not None and c > parts[n]['fmax'] for n, c in t['counts'].items()):
            errs['V39'].append(k)
        if any(parts[n]['emax'] is not None and c > parts[n]['emax'] for n, c in t['counts'].items()):
            errs['V55'].append(k)
        if not yes('BackNoneMix') and len({x['has_back'] for x in g}) > 1:
            errs['V40'].append(k)
        if not yes('FoilNoneMix') and len({x['foil'] is None for x in g}) > 1:
            errs['V15'].append(k)
        if not _emb_ok({x['emb'] for x in g}, p):
            errs['V16'].append(k)
        if not yes('FoilMaterialMix') and len({x['mat'] for x in g} - {None}) > 1:
            errs['V17'].append(k)
    for code, name in [('V11', f'Фарб на кожній стороні ≤ {min(maxc, 7)} і «К-сть фарб» = більша сторона'),
                       ('V12', 'Правила першого і другого прогонів лаку ВД на кожній стороні'),
                       ('V13', 'УФ-лак: не більше одного виду на стороні; правило міксу'),
                       ('V14', 'Правило CMYK / Pantone (лице і зворот окремо)'),
                       ('V15', 'Правило: мікс деталей з тисненням фольгою і деталей без тиснення фольгою на аркуші'), ('V16', f'Конгрев на аркуші: {p.get("EmbossMode")}'),
                       ('V17', 'Правило різних матеріалів фольги'),
                       ('V38', f'Debossing на аркуші: {p.get("DebossMode")}'),
                       ('V39', '«К-сть елементів тиснення фольгою»: позицій деталі на типі не більше'),
                       ('V40', 'Деталі зі зворотом і без звороту — за перемикачем'),
                       ('V55', '«К-сть кліше конгреву»: позицій деталі на типі не більше')]:
        ck(code, name, not errs[code], ', '.join(errs[code]))
    # v3.0.7: «короткі» елементи фольги (сума кліше < деталей у потоці) — незалежний підрахунок із входу
    unit = 'mat' if fcm == 3 else 'foil'
    capsum = defaultdict(int)
    for x in parts.values():
        if x['foil']:
            capsum[x[unit]] += min([p['PartsPerSheet']] + [v for v in (x['fmax_in'], x['emax']) if v is not None])
    short = {e for e, c in capsum.items() if c < p['ShortSide']}
    ws = R[S['schemes']]
    grids, cur = {}, None
    for row in ws.iter_rows(min_row=1):
        v = row[1].value if len(row) > 1 else None
        if isinstance(v, str) and re.match(r'^T\d+ — ', v):
            cur = v.split(' — ')[0]
            grids[cur] = {'head': v, 'rows': []}
        elif cur and _is_cell(v):
            cells = []
            for c in row[1:]:                        # будь-яка ширина сітки: до першої порожньої клітинки
                if not _is_cell(c.value):
                    break
                cells.append(c.value)
            grids[cur]['rows'].append(cells)
    ck('V18', 'Схема є для кожного типу', set(grids) == set(types))
    by_no = {int(r[0]): r[1] for r in R[S['parts']].iter_rows(min_row=2, values_only=True)}
    cell_err, flow_err, lab_err, pal_err, sig = [], [], [], [], {}
    for k, gd in grids.items():
        g = gd['rows']
        rot = 'потоки = стовпці' in gd['head']
        want = (p['ShortSide'], p['LongSide']) if rot else (p['LongSide'], p['ShortSide'])
        if (len(g), len(g[0]) if g else 0) != want or len({len(r) for r in g}) > 1:
            cell_err.append(f'{k}: сітка {len(g)}×{len(g[0]) if g else 0}, очікувалось {want[0]}×{want[1]}')
        cells = [c for r in g for c in r]
        sig[k] = tuple(tuple(c.split('\n')[0] for c in r) for r in g)
        if dict(Counter(by_no[int(c.split('\n')[0][1:])] for c in cells if c.startswith('#'))) != types[k]['counts'] \
                or sum(c.startswith(EMPTY_MARK) for c in cells) != types[k]['empty']:
            cell_err.append(k)
        flows = [list(c) for c in zip(*g)] if 'потоки = стовпці' in gd['head'] else g
        foil_flows = 0
        for f in flows:
            fp = [parts[by_no[int(c.split('\n')[0][1:])]] for c in f if c.startswith('#')]
            ms = {x['mat'] for x in fp} - {None}
            if len(ms) > 1:
                flow_err.append(k)
            fe = {x['foil'] for x in fp}
            if ((fcm == 1 and len(fe) > 1 and fe - {None}) or (fcm == 2 and len(fe - {None}) > 1)
                    or (fcm == 3 and None in fe and fe - {None})):
                flow_err.append(k)              # v3.0.9: без винятків — лише один елемент (+ порожні позиції)              # різні елементи фольги або фольга + без фольги в одному потоці
            foil_flows += bool(ms)
        if foil_flows > p['FoilFlowLimit']:
            flow_err.append(k)
        for c in cells:
            if not c.startswith('#'):
                continue
            x = parts[by_no[int(c.split('\n')[0][1:])]]
            cm = ' '.join(ch for key, ch in [('cyan', 'C'), ('magenta', 'M'), ('yellow', 'Y'), ('black', 'K')] if key in x['colors'])
            ln = c.split('\n')[1:]                     # v3.3.3: за рядками клітинки (а не підрядком)
            has = lambda pre: any(l.startswith(pre) for l in ln)
            foil_lines = [f'Ф: {element}' for element, _ in _foil_display_options(
                x['foil'], x['mat'], mats
            )]
            if ((any(line in ln for line in foil_lines) if x['foil'] else has('Ф: ')) != bool(x['foil']) or has('УФ: ') != bool(x['uf'])
                    or has('К: ') != bool(x['emb']) or (cm and f'CMYK: {cm}' not in ln)
                    or (bool(x['colors'] - CMYK) != has('P: ')) or has('ВД 1: ') != bool(x['vd'])
                    or has('ВД 2: ') != bool(x['vd2'])
                    or has('Зв: ') != x['has_back'] or has('Зв ВД 1: ') != bool(x['has_back'] and x['bvd'])
                    or has('Зв ВД 2: ') != bool(x['has_back'] and x['bvd2'])
                    or has('Зв УФ: ') != bool(x['has_back'] and x['buf'])
                    or (('Деб: ' + x['deb']) in ln if x['deb'] else has('Деб: ')) != bool(x['deb'])):
                lab_err.append(f'{k}:{c.splitlines()[0]}')
        if f"фарб: {types[k]['colors']}" not in gd['head']:
            pal_err.append(k)
    ck('V19', 'Схема: усі клітинки, номери деталей = позиції типу', not cell_err, ', '.join(cell_err))
    ck('V20', 'Схема: у потоці один матеріал фольги' + {1: ' і один елемент фольги без деталей без фольги',
       2: ' і один елемент фольги (деталі без фольги дозволені)', 3: ' (різні елементи, без деталей без фольги)',
       4: ' (різні елементи і деталі без фольги дозволені)'}[fcm] + '; ліміт потоків з фольгою', not flow_err, ', '.join(sorted(set(flow_err))))
    ck('V21', 'Схема: підписи Ф / К / Деб / ВД 1 / ВД 2 / УФ / CMYK / P / Зв відповідають деталі (лице і зворот)', not lab_err, ', '.join(lab_err[:5]))
    ck('V22', 'Схема: кількість фарб у заголовку = «Типи аркушів»', not pal_err, ', '.join(pal_err))
    V = {r[0]: r[1] for r in R[S['check']].iter_rows(min_row=2, values_only=True)}
    good = sum(t['n'] for t in types.values())
    ck('V23', 'Підсумки «Перевірки» = сумам по типах',
       V.get('Кількість типів аркушів') == len(types) and V.get('Чистих аркушів') == good
       and V.get('Надтираж усього, шт') == sum(max(0, printed[n] - x['q']) for n, x in parts.items()))
    probs = [r for r in R[S['problems']].iter_rows(min_row=2, values_only=True) if r[2] and 'Проблем не виявлено' not in str(r[2])]
    hard = [r for r in probs if r[1] in parts and ('допуск' in str(r[2]) or 'неможливо' in str(r[2]))
            and not str(r[2]).startswith('Дозволене відхилення')]
    ck('V24', 'Статус відповідає порушенням',
       str(V.get('Статус')).startswith('OK') == (not bad and not hard and not zero and len(devs) <= n_allow),
       f"статус {V.get('Статус')}")
    sc = []                                                  # «Варіанти розрахунку» — за назвами колонок (v3.0.5)
    if S['variants'] in R.sheetnames:
        vr = list(R[S['variants']].iter_rows(values_only=True))
        sc = [dict(zip(vr[0], r)) for r in vr[1:]]
    if sc:
        ck('V25', 'Варіанти: перший рядок = основний результат',
           sc[0]['Типів аркушів'] == len(types) and sc[0]['Чистих аркушів'] == good)
    else:
        ck('V25', 'Варіанти: перший рядок = основний результат', True, 'варіанти вимкнено')
    uf_err = [k for k, t in types.items() if t['row']['УФ-лак: позицій'] != sum(c for n, c in t['counts'].items() if parts[n]['uf'])]
    ck('V26', 'УФ-лак: позицій у «Типах аркушів» = позиції деталей з УФ', not uf_err, ', '.join(uf_err))
    # ---------- v2.8 ----------
    names = sorted(n for n in parts if printed[n] > 0)     # нерозміщені деталі (лист «Проблеми») не утворюють груп
    comp, seen = {}, set()
    for a in names:
        if a in seen:
            continue
        stack, cid = [a], len(set(comp.values()))
        seen.add(a)
        while stack:
            u = stack.pop()
            comp[u] = cid
            for b in names:
                if b not in seen and _pair_ok(parts[u], parts[b], p, yes):
                    seen.add(b)
                    stack.append(b)
    mixed = [k for k, t in types.items() if len({comp[n] for n in t['counts']}) > 1]
    ck('V27', 'Деталі різних груп сумісності ніколи не стоять на одному аркуші', not mixed, ', '.join(mixed))
    if S['reserve'] in R.sheetnames:
        RVa = list(R[S['reserve']].iter_rows(values_only=True))
        RV = [dict(zip(RVa[0], r)) for r in RVa[1:]]
        fin, glb = 'Типів (результат)', 'Нижня межа (гарантована)'
        ok28 = (sum(r[fin] for r in RV) == len(types) and all(r[glb] <= r[fin] for r in RV)
                and sum(r[glb] for r in RV) == V.get('Нижня межа кількості типів (гарантована)')
                and len(RV) == len(set(comp.values())))
        ck('V28', '«Резерв типів»: сума типів = результату; межа ≤ типів; сума меж = «Перевірці»; груп = незалежному підрахунку',
           ok28, f'груп {len(RV)} / {len(set(comp.values()))}')
    else:
        ck('V28', '«Резерв типів» присутній', False)
    dup = [k for k, s_ in Counter(sig.values()).items() if s_ > 1]
    ck('V29', 'Немає двох однакових розкладок (мали б бути злиті)', not dup, f'{len(dup)} дублікатів')
    tol_err = []
    for n, x in parts.items():
        shown = str(PS[n][10]) if n in PS and len(PS[n]) > 10 else ''
        exp = f"+{(tp * 100 if x['tp'] is None else x['tp']):g} / −{(tm * 100 if x['tm'] is None else x['tm']):g}"
        if not shown.startswith(exp) or (('індивідуальний' in shown) != (x['tp'] is not None or x['tm'] is not None)):
            tol_err.append(n)
    ck('V30', 'Індивідуальні допуски: «Допуск деталі, %» = вхідним значенням', not tol_err, ', '.join(tol_err[:5]))
    soft_rows = [n for n, r in PS.items() if r[9] == 'У допуску']
    ck('V31', f'Деталей з тиражем ≠ замовленому ≤ N ({n_allow}); «У допуску» на «Підсумку» = незалежному підрахунку',
       len(devs) <= n_allow and sorted(soft_rows) == sorted(devs) or (len(devs) > n_allow and len(soft_rows) == n_allow),
       f'з допуском: {len(devs)}, дозволено: {n_allow}, «У допуску»: {len(soft_rows)}')
    fe = [k for k, t in types.items()
          if t['row']['Фольга: позицій'] != sum(c for n, c in t['counts'].items() if parts[n]['foil'])
          or t['row']['Конгрев: позицій'] != sum(c for n, c in t['counts'].items() if parts[n]['emb'])]
    ck('V32', 'Фольга і конгрев: позиції в «Типах аркушів» = деталям', not fe, ', '.join(fe))
    # v3.0.9: 0 шт допустимо лише для деталі, яку НЕЗАЛЕЖНО неможливо розмістити (фарб > ліміту; «короткий» елемент
    # фольги без закупівлі кліше і без неповного аркуша) і яка є на «Проблемах» з «неможливо розмістити»
    listed = {r[1] for r in probs if 'неможливо' in str(r[2])}
    def cannot(n):
        x = parts[n]
        return (len(x['colors']) > min(maxc, 7) or len(x['back']) > min(maxc, 7)
                or (fcm in (1, 3) and x['foil'] and x[unit] in short and not buy and not allow_empty)
                or _alone_capped(n))
    zero_bad = [n for n in zero if not (cannot(n) and n in listed and n in unplaceable)]
    ck('V33', 'Жодна деталь не має 0 шт (крім незалежно підтверджених «неможливо розмістити» з причиною на «Проблемах»)',
       not zero_bad, ', '.join(zero_bad[:5]) or (f"не розміщено з причиною: {', '.join(zero)}" if zero else ''))
    if settings.get('export_pdf', True):
        pages = len(re.findall(rb'/Type\s*/Page(?![s\w])', Path(pdf).read_bytes())) if pdf and Path(pdf).exists() else -1
        ck('V34', 'PDF схем існує, сторінок = типів', pages == len(types), f'сторінок {pages}, типів {len(types)}')
    else:
        ck('V34', 'PDF схем існує, сторінок = типів', True, 'PDF вимкнено в settings.json')
    if input_hash:
        now = hashlib.sha256(Path(inp).read_bytes()).hexdigest()
        ck('V35', 'Вхідний файл не змінено (SHA-256 до = після)',
           now == input_hash and V.get('Контрольна сума вхідного файла (SHA-256)') == input_hash, now[:16])
    else:
        ck('V35', 'Вхідний файл не змінено (SHA-256 до = після)', True, 'контрольна сума не передана')
    if sc:
        ck('V36', 'Варіанти: «стандартні параметри» пораховані тим самим методом, що й основний',
           len(sc) > 1 and ('Точна модель' in str(sc[0]['Метод'])) == ('Точна модель' in str(sc[1]['Метод']))
           and isinstance(sc[1]['Типів аркушів'], int) and sc[1]['Типів аркушів'] <= sc[0]['Типів аркушів'] + 1,
           f"{sc[0]['Метод']} / {sc[1]['Метод']}")
        adv = [r for r in sc if str(r['Сценарій']).startswith('Порада групи')]
        exp = {v['no']: v.get('expected') for v in (variants_json or [])}
        bad37 = [str(r['Сценарій'])[:40] for r in adv
                 if not (isinstance(r['Типів аркушів'], int) and isinstance(exp.get(r['№']), int)
                         and r['Типів аркушів'] <= exp[r['№']])]
        ck('V37', 'Порадник: застосована порада справді прибирає тип', not bad37,
           f'перевірено порад: {len(adv)}' + ('; не спрацювали: ' + '; '.join(bad37) if bad37 else ''))
    else:
        ck('V36', 'Варіанти: метод стандартного рядка', True, 'варіанти вимкнено')
        ck('V37', 'Порадник: застосована порада прибирає тип', True, 'варіанти вимкнено')
    # ---------- v3.0.2 ----------
    bad41 = []
    for k, t in types.items():
        exp_item = [(parts[re.sub(r'^#\d+ ', '', l)]['item'] or '—', c) for l, c in t['parts_lines']]
        exp_code = [(parts[re.sub(r'^#\d+ ', '', l)]['code'] or '—', c) for l, c in t['parts_lines']]
        if t['code'] != exp_code or t['item'] != exp_item:
            bad41.append(k)
    ck('V41', '«Типи аркушів»: Code і New Item number — ті самі деталі, порядок і позиції, що в «Деталі на аркуші»; кожна з нового рядка',
       not bad41, ', '.join(bad41))
    WS = R[S['schemes']]
    grid_w = max((len(g['rows'][0]) for g in grids.values() if g['rows']), default=0)
    leg_cols = [i for row in WS.iter_rows(min_row=1) for i, c in enumerate(row) if c.value == '№']
    gap_col = 1 + grid_w                                     # 0-based індекс стовпця одразу після сітки
    gap_empty = all(len(row) <= gap_col or row[gap_col].value in (None, '') for row in WS.iter_rows(min_row=4))
    ck('V42', 'Схеми: легенда праворуч від сітки через порожній стовпець, не накладається на схему',
       bool(leg_cols) and min(leg_cols) > gap_col and gap_empty, f'сітка {grid_w} ст., легенда з {min(leg_cols) + 1 if leg_cols else "—"}')
    L, Sd = p['LongSide'], p['ShortSide']
    rules_txt = ' '.join(str(r[2]) for r in R[S['rules']].iter_rows(min_row=2, values_only=True))
    ck('V43', f'«Правила»: геометрія аркуша = параметрам запуску ({L} × {Sd} = {L * Sd})',
       (f'= {L} × {Sd} = {L * Sd} ' in rules_txt
        or f'{L} flows × {Sd} positions per flow = {L * Sd}' in rules_txt)
       and ('7 × 3 = 21' not in rules_txt or (L, Sd) == (7, 3)))
    th_all = ' '.join(str(c.value or '') for ws_ in R.worksheets for c in ws_[1]) + ' ' + ' '.join(
        str(c.value or '') for row in WS.iter_rows(max_col=2) for c in row) + ' ' + ' '.join(
        str(r[0]) for r in R[S['check']].iter_rows(min_row=2, values_only=True))
    ck('V44', 'Термін «Чистих аркушів» скрізь у результаті (старий термін відсутній)',
       'обрих аркушів' not in th_all and 'Чистих аркушів' in th_all)
    # V45: легенда схеми — Code і New Item number кожної деталі = вхідному файлу
    bad45, hdr_pos = [], None
    for row in WS.iter_rows(min_row=1):
        vals = [c.value for c in row]
        if '№' in vals and 'Code' in vals and 'New Item number' in vals:
            hdr_pos = (vals.index('№'), vals.index('Деталь'), vals.index('Code'), vals.index('New Item number'),
                       vals.index('Фольга (колір)') if 'Фольга (колір)' in vals else None)
            continue
        if hdr_pos and len(vals) > hdr_pos[3] and isinstance(vals[hdr_pos[0]], str) and vals[hdr_pos[0]].startswith('#'):
            nm = vals[hdr_pos[1]]
            if nm in parts and (vals[hdr_pos[2]] != (parts[nm]['code'] or '—') or vals[hdr_pos[3]] != (parts[nm]['item'] or '—')):
                bad45.append(f'{nm}')
            if nm in parts and hdr_pos[4] is not None and mats:     # v3.3.4: «Фольга (колір)» — незалежно
                x = parts[nm]
                got = str(vals[hdr_pos[4]] or '')
                if x['foil']:
                    material = x['mat']
                    options = _foil_display_options(x['foil'], material, mats)
                    if not any(got.casefold().startswith(
                            f'{element_label} ({color_label}'.casefold()
                    ) for element_label, color_label in options):
                        bad45.append(f'{nm}: фольга')
                elif got != '—':
                    bad45.append(f'{nm}: фольга')
    ck('V45', 'Схеми: Code, New Item number і «Фольга (колір)» у легенді = вхідному файлу', hdr_pos is not None and not bad45,
       ', '.join(bad45[:5]) if bad45 else ('немає колонок у легенді' if hdr_pos is None else ''))
    # V46 (v3.0.4): «Лак ВД», «Фольга: типи», «Конгрев: типи» — «назва:позицій»; «УФ-лак: деталі» — деталь і New Item number
    no_of = {nm: no for no, nm in by_no.items()}
    foil_locales = [locale for _, locale in available_locales()]
    bad46 = []
    for k, t in types.items():
        rd = t['row']
        vf1, vb1, vf2, vb2 = Counter(), Counter(), Counter(), Counter()
        fo_by_locale = {locale: Counter() for locale in foil_locales}
        em, uff, ufb = Counter(), Counter(), Counter()
        for n, c in t['counts'].items():
            x = parts[n]
            if x['vd']:
                vf1[x['vd']] += c
            if x['has_back'] and x['bvd']:
                vb1[x['bvd']] += c
            if x['vd2']:
                vf2[x['vd2']] += c
            if x['has_back'] and x['bvd2']:
                vb2[x['bvd2']] += c
            if x['foil']:
                for locale, (element_label, _) in zip(
                        foil_locales, _foil_display_options(x['foil'], x['mat'], mats)):
                    fo_by_locale[locale][element_label] += c
            if x['emb']:
                em[x['emb']] += c
            if x['uf']:
                uff[x['uf']] += c
            if x['has_back'] and x['buf']:
                ufb[x['buf']] += c
        exp_uf = sorted(uff.items()) + sorted(('зворот: ' + a, b) for a, b in ufb.items())
        gg = [parts[n] for n in t['counts']]
        def _side(vk1, vk2, uk, mem):
            return (f"ВД 1-го прогону: {' / '.join(sorted({x[vk1] for x in mem if x[vk1]})) or '—'}; "
                    f"ВД 2-го прогону: {' / '.join(sorted({x[vk2] for x in mem if x[vk2]})) or '—'}; "
                    f"УФ: {' / '.join(sorted({x[uk] for x in mem if x[uk]})) or '—'}")
        bk_ = [x for x in gg if x['has_back']]
        exp_lac = (_side('vd', 'vd2', 'uf', gg) if not bk_ else
                   f"лице: {_side('vd', 'vd2', 'uf', gg)} | зворот: {_side('bvd', 'bvd2', 'buf', bk_)}")
        exp_vd1 = sorted(vf1.items()) + sorted(('зворот: ' + a, b) for a, b in vb1.items())
        exp_vd2 = sorted(vf2.items()) + sorted(('зворот: ' + a, b) for a, b in vb2.items())
        order = sorted(t['counts'], key=lambda n: no_of[n])
        det = {'Лак ВД 1-ий прогін: деталі': lambda x: x['vd'] or (x['has_back'] and x['bvd']),
               'Лак ВД 2-ий прогін: деталі': lambda x: x['vd2'] or (x['has_back'] and x['bvd2']),
               'УФ-лак: деталі': lambda x: x['uf'] or (x['has_back'] and x['buf']),
               'Фольга: деталі': lambda x: x['foil'], 'Конгрев: деталі': lambda x: x['emb'],
               'Зворот: деталі': lambda x: x['has_back'], 'Debossing: деталі': lambda x: x['deb']}
        det_bad = [h for h, f in det.items()
                   if lines(rd.get(h)) != [(f'#{no_of[n]:02d}', t['counts'][n]) for n in order if f(parts[n])]
                   or (rd.get(h) == '—') != (not any(f(parts[n]) for n in order))]
        if (lines(rd.get('Лак ВД 1-ий прогін')) != exp_vd1
                or lines(rd.get('Лак ВД 2-ий прогін')) != exp_vd2
                or not any(lines(rd.get('Фольга: типи')) == sorted(counts.items())
                           for counts in fo_by_locale.values())
                or lines(rd.get('Конгрев: типи')) != sorted(em.items()) or det_bad
                or lines(rd.get('УФ-лак: типи')) != exp_uf or rd.get('Лаки') != exp_lac):
            bad46.append(k + (f' ({", ".join(det_bad)})' if det_bad else ''))
    ck('V46', '«Типи аркушів»: обидва прогони ВД-лаку / УФ-лак / Фольга / Конгрев — позицій на аркуші; «Лаки» — по сторонах; «…: деталі» — «#№:позицій» кожної деталі',
       not bad46, ', '.join(bad46))
    # V47 (v3.0.5): «Варіанти розрахунку» — різниця чистих аркушів, Парето, висновок за чистими аркушами
    if sc:
        num = [r for r in sc if isinstance(r['Типів аркушів'], int)]
        m0 = sc[0]
        k = lambda r: (r['Типів аркушів'], r['Чистих аркушів'], r['Порушень допуску'])
        bad47 = []
        for r in num:
            if r['Різниця чистих аркушів'] != r['Чистих аркушів'] - m0['Чистих аркушів']:
                bad47.append(f"№{r['№']}: різниця")
            dominated = any(all(a <= b for a, b in zip(k(o), k(r))) and k(o) != k(r) for o in num if o is not r)
            if (str(r['Оцінка']).startswith('найкращий')) == dominated:
                bad47.append(f"№{r['№']}: Парето")
            if r['№'] != m0['№'] and 'видати' in str(r['Висновок']).lower():
                bad47.append(f"№{r['№']}: висновок")
        for r in sc:
            if not isinstance(r['Типів аркушів'], int) and str(r['Оцінка'] or '') not in ('', 'None'):
                bad47.append(f"№{r['№']}: оцінка без чисел")
        ck('V47', 'Варіанти: «Різниця чистих аркушів» = чисті − чисті основного; «найкращий (Парето)» = не домінований; '
           'висновок за чистими аркушами', not bad47, ', '.join(bad47[:6]))
        if variants_json is not None:
            js = {v['no']: v for v in variants_json}
            bad48 = [r['№'] for r in sc if r['№'] not in js or js[r['№']]['types'] != (r['Типів аркушів'] if isinstance(
                r['Типів аркушів'], int) else None) or (js[r['№']]['good'] or None) != (r['Чистих аркушів'] if isinstance(
                    r['Чистих аркушів'], int) else None)]
            ck('V48', 'Файл .variants.json (кнопка «Застосувати варіант») = листу «Варіанти розрахунку»',
               not bad48 and len(js) == len(sc), ', '.join(map(str, bad48[:6])))
        else:
            ck('V48', 'Файл .variants.json = листу «Варіанти розрахунку»', True, 'не передано')
    else:
        ck('V47', 'Варіанти: різниця чистих аркушів, Парето, висновок', True, 'варіанти вимкнено')
        ck('V48', 'Файл .variants.json = листу «Варіанти розрахунку»', True, 'варіанти вимкнено')
    # V49 (v3.0.6): «Максимум типів аркушів для однієї деталі» — незалежний підрахунок з «Типів аркушів»
    lim = int(p.get('MaxTypesPerPart') or 0)
    on = defaultdict(set)
    for k, t in types.items():
        for n, c in t['counts'].items():
            if c > 0:
                on[n].add(k)
    over = [f'{n}: {len(v)} типів' for n, v in on.items() if lim > 0 and len(v) > lim]
    sh = list(R[S['summary']].iter_rows(values_only=True))
    hd = {h: i for i, h in enumerate(sh[0])} if sh else {}
    col_bad = []
    if 'Типів аркушів з деталлю' in hd and 'На типах аркушів' in hd:
        for r in sh[1:]:
            n = r[hd['Деталь']]
            listed = {x.strip() for x in str(r[hd['На типах аркушів']] or '').split(',') if x.strip() not in ('', '—')}
            if r[hd['Типів аркушів з деталлю']] != len(on.get(n, ())) or listed != on.get(n, set()):
                col_bad.append(str(n))
    else:
        col_bad.append('немає колонок «Типів аркушів з деталлю» / «На типах аркушів»')
    ck('V49', 'Кожна деталь не більше ніж на «Максимум типів аркушів для однієї деталі» '
       f'({lim if lim else "без обмеження"}) типах; колонки «Підсумку» = незалежному підрахунку',
       not over and not col_bad, '; '.join((over + col_bad)[:6]) or
       f'найбільше: {max((len(v) for v in on.values()), default=0)}')
    # V50 (v3.0.7): розміщені деталі не позначені «неможливо розмістити»; «короткі» елементи фольги — лише з деталями без фольги
    wrong = [str(r[1]) for r in probs if r[1] in parts and printed[r[1]] > 0 and 'неможливо' in str(r[2])]
    if fcm in (1, 3) and not buy and not allow_empty:     # без закупівлі і неповного аркуша
        wrong += [f'{n}: розміщено, хоча кліше «{x["foil"]}» не заповнюють потік' for n, x in parts.items()
                  if x['foil'] and x[unit] in short and printed[n] > 0]
    ck('V50', 'Деталь, розміщена на аркуші, не має повідомлення «неможливо розмістити»; елемент фольги, кліше якого не '
       'заповнюють потік, розміщується лише при закупівлі кліше або неповному аркуші (у потоці — лише він і порожні позиції)',
       not wrong, ', '.join(wrong[:5]) or (f"короткі елементи: {', '.join(sorted(short))}" if short else ''))
    # V51 (v3.0.8): деталі «на склад» — лише вибрані користувачем; надлишок не входить у N; статус «На склад»
    st_bad = []
    for n, r in PS.items():
        if n not in parts:
            continue
        if r[9] == 'На склад' and not (n in stock and printed[n] > parts[n]['q']):
            st_bad.append(f'{n}: «На склад» без вибору')
        if n in stock and printed[n] > parts[n]['q'] and r[9] != 'На склад':
            st_bad.append(f'{n}: надлишок на склад має статус «{r[9]}»')
    ck('V51', 'Деталі «на склад»: без ліміту вгору лише вибрані деталі; надлишок не входить у N; статус «На склад»',
       not st_bad, '; '.join(st_bad[:5]) or (f'вибрано: {len(stock & set(parts))}' if stock else 'вимкнено'))
    # V52 (v3.0.8): «Докупити кліше» = макс. позицій деталі на одному типі − кліше з входу (незалежно)
    hs = {h: i for i, h in enumerate(sh[0])} if sh else {}
    bad52 = []
    if 'Докупити кліше' in hs:
        raw = _read_input(inp, settings, mats, p.get('_Sheet'))
        for r in sh[1:]:
            n = r[hs['Деталь']]
            if n not in raw or not raw[n]['foil']:
                continue
            mp = max((t['counts'].get(n, 0) for t in types.values()), default=0)
            exp = max(0, mp - raw[n]['fmax']) if raw[n]['fmax'] is not None else 0
            if r[hs['Макс. позицій на одному типі']] != mp or r[hs['Докупити кліше']] != exp:
                bad52.append(str(n))
            if not buy and exp:
                bad52.append(f'{n}: докупити {exp}, але «Закуповувати кліше» = Ні')
    else:
        bad52.append('немає колонок «Докупити кліше»')
    ck('V52', '«Докупити кліше» = макс. позицій на одному типі − кліше з входу; без закупівлі — 0',
       not bad52, '; '.join(bad52[:5]) or ('закупівля кліше: так' if buy else 'закупівля кліше: ні'))
    # V56 (v3.10.0): «Докупити кліше конгреву» = макс. позицій деталі на одному типі − кліше конгреву з входу (незалежно)
    bad56 = []
    if 'Докупити кліше конгреву' in hs:
        raw = _read_input(inp, settings, mats, p.get('_Sheet'))
        for r in sh[1:]:
            n = r[hs['Деталь']]
            if n not in raw or not raw[n]['emb']:
                continue
            mp = max((t['counts'].get(n, 0) for t in types.values()), default=0)
            exp = max(0, mp - raw[n]['emax']) if raw[n]['emax'] is not None else 0
            have = raw[n]['emax'] if raw[n]['emax'] is not None else 'без обмеження'
            if r[hs['Докупити кліше конгреву']] != exp or r[hs['Кліше конгреву (вхід)']] != have:
                bad56.append(str(n))
            if not buy_e and exp:
                bad56.append(f'{n}: докупити {exp}, але «Закуповувати кліше конгреву» = Ні')
    else:
        bad56.append('немає колонок «Докупити кліше конгреву»')
    ck('V56', '«Докупити кліше конгреву» = макс. позицій на одному типі − кліше конгреву з входу; без закупівлі — 0',
       not bad56, '; '.join(bad56[:5]) or ('закупівля кліше конгреву: так' if buy_e else 'закупівля кліше конгреву: ні'))
    # V53 (v3.1.0): «Альтернативні розкладки» — кожен тип повний (позицій = аркушу), кожна деталь у допуску (незалежно)
    bad53 = []
    if S.get('alts') in R.sheetnames:
        alt = defaultdict(list)
        for r in R[S.get('alts')].iter_rows(min_row=2, values_only=True):
            if r[0] and r[0] != '—':
                cnt = {re.sub(r'^#\d+ ', '', l): c for l, c in lines(r[4])}
                if sum(cnt.values()) != p['LongSide'] * p['ShortSide']:
                    bad53.append(f'{r[2]}: позицій {sum(cnt.values())}')
                alt[r[0]].append((cnt, r[3]))
        try:
            from engine.processor import solver_config
            alt_tol = float(solver_config(settings).get('alt_tolerance_pct', 2))
        except Exception:
            alt_tol = 2.0
        S_ = p['ShortSide']
        flim = min(p.get('FoilFlowLimit', p['LongSide']), p['LongSide'])
        def _issued(ts):
            out = 0
            for cnt_, n_ in ts:
                g_ = [parts[n] for n in cnt_ if n in parts]
                bk_ = [x for x in g_ if x['has_back']]
                nc_ = max(len(set().union(*(x['colors'] for x in g_))) if g_ else 0,
                          len(set().union(*(x['back'] for x in bk_))) if bk_ else 0)
                out += n_ + math.ceil(n_ * norm(nc_, n_) / 100 - 1e-9)
            return out
        for a, ts in alt.items():
            pr = Counter()
            on_t = defaultdict(int)
            for cnt, n_ in ts:
                for nm, c in cnt.items():
                    pr[nm] += c * n_
                    on_t[nm] += 1
                # v3.3.0: повна перевірка кожного типу альтернативи — ті самі правила, що й для основного плану
                g = [parts[n] for n in cnt if n in parts]
                if _side_bad(g, 0, p, yes) | _side_bad(g, 1, p, yes):
                    bad53.append(f'{a}: фарби / лаки / CMYK-Pantone')
                if not _emb_ok({x['emb'] for x in g}, p) or not _deb_ok({x['deb'] for x in g}, p):
                    bad53.append(f'{a}: конгрев / Debossing')
                if any(not _pair_ok(g[i], g[j], p, yes) for i in range(len(g)) for j in range(i + 1, len(g))):
                    bad53.append(f'{a}: несумісні деталі на одному аркуші')
                if any(parts[n]['cap'] is not None and c > parts[n]['cap'] for n, c in cnt.items() if n in parts):
                    bad53.append(f'{a}: позицій більше, ніж кліше')
                fu = defaultdict(int)
                for n, c in cnt.items():
                    if n in parts and parts[n]['foil']:
                        fu[parts[n]['foil'] if fcm in (1, 2) else parts[n]['mat']] += c
                if sum(-(-v // S_) for v in fu.values()) > flim:
                    bad53.append(f'{a}: потоків з фольгою більше за ліміт')
            if lim > 0 and any(v > lim for v in on_t.values()):
                bad53.append(f'{a}: деталь на більшій кількості типів, ніж дозволено ({lim})')
            names_a = set(pr)
            cids = {comp[n] for n in names_a if n in comp}
            group = {n for n, c_ in comp.items() if c_ in cids}
            miss = sorted(group - {n for n, v in pr.items() if v > 0})
            if miss:
                bad53.append(f'{a}: не покрито деталі групи: {", ".join(miss[:3])}')
            dev_in = 0
            for nm, v in pr.items():
                x = parts.get(nm)
                if not x:
                    bad53.append(f'{a}: невідома деталь {nm}')
                    continue
                ptp = tp if x['tp'] is None else x['tp'] / 100
                ptm = tm if x['tm'] is None else x['tm'] / 100
                lo, hi = max(1, math.ceil(x['q'] * (1 - ptm) - 1e-9)), math.floor(x['q'] * (1 + ptp) + 1e-9)
                if nm in stock:
                    hi = float('inf')
                if not lo <= v <= hi:
                    bad53.append(f'{a}: {nm} {v} поза {lo}–{hi}')
                elif v != x['q'] and not (nm in stock and v > x['q']):
                    dev_in += 1
            dev_out = sum(1 for n in devs if n not in group)
            if dev_in + dev_out > n_allow:
                bad53.append(f'{a}: деталей з допуском {dev_in} + {dev_out} поза групою > N = {n_allow}')
            base_ts = [(t['counts'], t['n']) for t in types.values() if set(t['counts']) & group]
            if base_ts and _issued(ts) > _issued(base_ts) * (1 + alt_tol / 100) + 1:
                bad53.append(f'{a}: аркушів з приладкою більше ніж +{alt_tol:g} % від основного')
    ck('V53', '«Альтернативні розкладки» (повна перевірка v3.3.0): кожен тип повний; фарби, лаки, CMYK/Pantone, конгрев, '
       'Debossing, сумісність, кліше, потоки фольги; ліміт типів на деталь; усі деталі групи покриті; допуск і спільний N; '
       'аркуші з приладкою не більше ніж +% від основного', not bad53,
       '; '.join(bad53[:5]) or ('немає листа' if S.get('alts') not in R.sheetnames else ''))
    # V54 (v3.1.0): «Ціна типів» — позначка Парето = не домінований рядок за (типи, чисті аркуші, надтираж)
    bad54 = []
    if S.get('price') in R.sheetnames:
        pr_ = [r for r in R[S.get('price')].iter_rows(min_row=2, values_only=True) if isinstance(r[0], int)]
        for r in pr_:
            dom = any(o[0] <= r[0] and o[1] <= r[1] and o[2] <= r[2] and o[:3] != r[:3] for o in pr_)
            if (r[6] == 'так') == dom:
                bad54.append(f'{r[0]} типів')
        main_row = [r for r in pr_ if r[0] == len(types)]
        if main_row and main_row[0][1] != good:
            bad54.append('рядок основного результату ≠ чистим аркушам')
    ck('V54', '«Ціна типів»: «Парето = так» лише для не домінованих рядків; рядок основного результату = результату',
       not bad54, ', '.join(bad54[:5]))
    R.close()
    return sorted(checks, key=lambda c: c[0])


TIMING_SHEET = 'Час етапів'


def attach(result, checks, timing=None):
    """Adds the «Самоперевірка» sheet; on any error the status is red in «Перевірка» and the tab is red.
    v3.6.0: timing — рядки таймера (engine.timing.Timer.table()) → лист «Час етапів» (останнім, після самоперевірки,
    тому самоперевірка цей лист не читає; він не впливає на результат)."""
    from engine.processor import add_sheet
    from engine.timing import HEAD as T_HEAD
    wb = load_workbook(result, rich_text=True)          # rich_text: інакше червоні «:позицій» втратяться при збереженні
    sheet_map, _ = _result_maps(wb)
    ws = add_sheet(wb, sheet_map['selfcheck'], ['Код', 'Перевірка', 'Статус', 'Деталі'], [list(c) for c in checks],
                   {'Перевірка': 70, 'Деталі': 60})
    if timing:
        add_sheet(wb, TIMING_SHEET, T_HEAD, timing, {'Етап': 52, 'Примітка': 70})
    red = PatternFill('solid', fgColor='FFC7CE')
    green = PatternFill('solid', fgColor='C6EFCE')
    ws.conditional_formatting.add(f'C2:C{ws.max_row}', CellIsRule(operator='equal', formula=['"ПОМИЛКА"'], fill=red))
    ws.conditional_formatting.add(f'C2:C{ws.max_row}', CellIsRule(operator='equal', formula=['"OK"'], fill=green))
    errors = [c[0] for c in checks if c[2] != 'OK']
    chk = wb[sheet_map['check']]
    for r in range(2, chk.max_row + 1):
        if chk.cell(r, 1).value == 'Самоперевірка':
            cell = chk.cell(r, 2)
            cell.value = f'OK ({len(checks)}/{len(checks)})' if not errors else 'ПОМИЛКА: ' + ', '.join(errors)
            cell.fill = green if not errors else red
            cell.font = Font(name='Arial', bold=True, color='006100' if not errors else '9C0006')
    if errors:
        ws.sheet_properties.tabColor = 'C00000'
        chk.sheet_properties.tabColor = 'C00000'
    wb.save(result)
    wb.close()

"""Export the «Схеми» sheet to offline A4 landscape PDFs.

PDF fonts are selected by each locale package and checked for missing glyphs.
"""
from pathlib import Path
import logging
import unicodedata

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, PageBreak, Spacer, KeepInFrame


_FONT_CACHE = {}
_SHAPED_COUNTER = [0]
_JOINERS = '\u200c\u200d'


_DEFAULT_FALLBACK_FONTS = ({'regular': 'DejaVuSans.ttf', 'bold': 'DejaVuSans-Bold.ttf'},)


def _load_font(locale_code, tag, weight, file_name, root):
    cache_key = (locale_code, tag, weight, file_name)
    name = f'PPS-{locale_code}-{tag}-{weight}'
    if cache_key not in _FONT_CACHE:
        path = root / file_name
        if not path.is_file():
            raise FileNotFoundError(f"PDF font for locale {locale_code!r} is missing: {path}")
        font = TTFont(name, str(path))
        _FONT_CACHE[cache_key] = set(font.face.charWidths)
        pdfmetrics.registerFont(font)
    return name, _FONT_CACHE[cache_key]


def _fonts(locale, catalog):
    """Primary locale font + fallback chain (v3.8.1).

    Customer data (part names, foil names) is never translated, so a CJK
    locale still has to print Cyrillic/Latin values and vice versa. The
    locale package may declare ``pdf_fallback_fonts``; DejaVu Sans (shipped
    with the program) is always appended as the last fallback.
    """
    from engine.processor import project_root
    from engine.i18n_keys import canonical_locale

    locale_code = canonical_locale(locale)
    root = project_root() / 'templates' / 'fonts'
    chain_files = [catalog['pdf_fonts']]
    chain_files += [f for f in (catalog.get('pdf_fallback_fonts') or []) if isinstance(f, dict)]
    for f in _DEFAULT_FALLBACK_FONTS:
        if f not in chain_files:
            chain_files.append(f)
    chain = {'regular': [], 'bold': []}
    for idx, files in enumerate(chain_files):
        for weight in ('regular', 'bold'):
            file_name = files.get(weight) or files.get('regular')
            chain[weight].append(_load_font(locale_code, 'f%d' % idx, weight, file_name, root))
    names = {w: chain[w][0][0] for w in chain}
    pdfmetrics.registerFontFamily(
        f'PPS-{locale_code}', normal=names['regular'], bold=names['bold'],
        italic=names['regular'], boldItalic=names['bold'])
    return names, chain


def _make_shaper(locale, catalog):
    """v3.9.6: HarfBuzz-шейпер для писемностей зі складним шейпінгом (поле ``pdf_shaping_font`` мовного пакета)."""
    file_name = catalog.get('pdf_shaping_font')
    if not file_name:
        return None, None
    from engine.processor import project_root
    from engine.i18n_keys import canonical_locale
    from engine.shaping import ShapedFont, ShapingUnavailable
    code = canonical_locale(locale)
    try:
        shaper = ShapedFont(project_root() / 'templates' / 'fonts' / file_name, language=code.split('-')[0])
    except ShapingUnavailable as exc:
        raise ValueError(f"PDF fonts for locale {locale!r} does not cover shaping: {exc}") from exc
    _SHAPED_COUNTER[0] += 1
    return shaper, f'PPS-{code}-shaped-{_SHAPED_COUNTER[0]}'


def _register_shaped(shaper, name, family_suffix):
    from io import BytesIO
    pdfmetrics.registerFont(TTFont(name, BytesIO(shaper.build_ttf(f'PPS{family_suffix}'))))


def _rtl_visual(text):
    """Visual-order string for ReportLab: Arabic-script shaping + Unicode BiDi."""
    try:
        import arabic_reshaper
        from bidi import get_display
    except ImportError as exc:  # pragma: no cover
        raise ValueError("RTL PDF needs the packages arabic-reshaper and python-bidi") from exc
    return get_display(arabic_reshaper.reshape(text))


def _esc(s):
    return str(s).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def export(types, by, p, path, locale='uk'):
    """v3.9.0: якщо шрифти мови не покривають текст (напр. рідкісні знаки), PDF створюється англійськими підписами —
    розрахунок не втрачається. Мову PDF фіксує і поле ``pdf_locale`` мовного пакета."""
    try:
        return _export(types, by, p, path, locale=locale)
    except ValueError as exc:
        if 'does not cover' not in str(exc) or str(locale).lower().startswith('en'):
            raise
        logging.getLogger('PrintPlan.i18n').warning('PDF %s: %s — підписи PDF англійською', locale, exc)
        return _export(types, by, p, path, locale='en')
    except Exception as exc:  # noqa: BLE001
        # v3.9.6: збій HarfBuzz-шейпінгу (напр. неповна збірка EXE) не губить розрахунок — підписи PDF англійською
        from engine.i18n_keys import localized_catalog, pdf_locale
        try:
            shaped = bool(localized_catalog(pdf_locale(locale)).get('pdf_shaping_font'))
        except Exception:  # noqa: BLE001
            shaped = False
        if not shaped or str(locale).lower().startswith('en'):
            raise
        logging.getLogger('PrintPlan.i18n').warning('PDF %s: збій шейпінгу (%s: %s) — підписи PDF англійською',
                                                     locale, type(exc).__name__, exc)
        return _export(types, by, p, path, locale='en')


def _export(types, by, p, path, locale='uk'):
    from engine.processor import grid_cells, effects, scheme_header, legend_rows, LEGEND_HEAD, EMPTY, foil_fill, uf_border
    from engine.i18n_keys import localized_catalog, translate_schema_abbreviations, translate_text

    from engine.i18n_keys import is_rtl, pdf_locale
    path = Path(path)
    locale = pdf_locale(locale)               # v3.9.0: писемність без шрифтів/шейпінгу → підписи PDF мовою pdf_locale
    catalog = localized_catalog(locale)
    rtl = is_rtl(locale)
    font_names, font_chain = _fonts(locale, catalog)
    pdf_labels = catalog.get('pdf') or {}
    shaper, shaped_base = _make_shaper(locale, catalog)        # v3.9.6: деванагарі/бенгалі/телугу/тамільська/тайська
    shaped = [shaped_base]                                      # ім'я шрифту в розмітці: заглушка → справжній (див. нижче)

    def checked_text(value, weight='regular'):
        """Return escaped Paragraph markup; characters missing in the primary
        font are printed with the first fallback font that has the glyph."""
        text = str(value)
        if any(unicodedata.bidirectional(char) in {'R', 'AL', 'AN'} for char in text):
            if not rtl:
                raise ValueError(
                    f"PDF export for locale {locale!r} does not yet support right-to-left text"
                )
            text = _rtl_visual(text)           # v3.9.0: арабське шейпінг + порядок BiDi (ReportLab їх не виконує)
        chain = font_chain[weight]
        runs, missing = [], set()
        for char in text:
            idx = 0
            if shaper is not None and char in _JOINERS:
                idx = -1                                      # ZWJ/ZWNJ — частина шейпінгу слова
            elif shaper is not None and ord(char) > 0x7F and not char.isspace() \
                    and ord(char) not in chain[0][1] and shaper.covers(char):
                idx = -1                                      # символ писемності → шейпінг HarfBuzz
            elif ord(char) not in chain[0][1] and not char.isspace():
                idx = next((i for i, (_, cov) in enumerate(chain) if ord(char) in cov), None)
                if idx is None:
                    missing.add(char)
                    idx = 0
            if runs and runs[-1][0] == idx:
                runs[-1][1].append(char)
            else:
                runs.append([idx, [char]])
        if missing:
            characters = ' '.join(f'U+{ord(char):04X}' for char in sorted(missing)[:12])
            raise ValueError(f"PDF fonts for locale {locale!r} does not cover {characters}")
        def render(idx, chars):
            if idx == 0:
                return _esc(''.join(chars))
            if idx == -1:
                return f'<font name="{shaped[0]}">{_esc(shaper.shape_word("".join(chars)))}</font>'
            return f'<font name="{chain[idx][0]}">{_esc("".join(chars))}</font>'
        return ''.join(render(idx, chars) for idx, chars in runs)

    def label(key, fallback, weight='regular'):
        return checked_text(pdf_labels.get(key, fallback), weight)

    def pdf_text(value, weight='regular'):
        value = translate_schema_abbreviations(locale, value)
        return checked_text(translate_text(locale, ('pdf_text', 'excel_text'), value), weight)

    ls = 1.3 if shaper is not None else 1.0                   # висока писемність: більший міжрядковий інтервал
    st_title = ParagraphStyle('t', fontName=font_names['bold'], fontSize=9.5, leading=12 * ls)
    st_note = ParagraphStyle('n', fontName=font_names['regular'], fontSize=7, leading=9 * ls,
                             textColor=colors.HexColor('#444444'))
    st_cell = ParagraphStyle('c', fontName=font_names['regular'], fontSize=6.3, leading=7.6 * ls, alignment=1)
    st_cellb = ParagraphStyle('cb', parent=st_cell, fontName=font_names['bold'])
    st_leg = ParagraphStyle('l', fontName=font_names['regular'], fontSize=6.5, leading=8 * ls)
    st_legb = ParagraphStyle('lb', parent=st_leg, fontName=font_names['bold'])
    doc = SimpleDocTemplate(str(path), pagesize=landscape(A4), leftMargin=10 * mm, rightMargin=10 * mm,
                            topMargin=9 * mm, bottomMargin=9 * mm,
                            title=str(pdf_labels.get('title', 'Схеми аркушів')), author='Print Plan Solver')
    width = landscape(A4)[0] - 20 * mm
    def note_markup():
        return label(
            'note',
            'Ф: — фольга (заливка — колір фольги, розшифровка в заголовку; білий — без фольги, фіолетовий — колір не '
            'розпізнано). К: — конгрев. ВД 1: / ВД 2: — лаки ВД першого / другого прогонів на лиці. '
            'УФ: — УФ-лак лиця. Синя рамка: суцільна — УФ лиця, '
            'пунктирна — УФ лише звороту, подвійна — УФ з обох сторін. CMYK: — тріадні фарби деталі. P: — Pantone. '
            'Зв: — фарби звороту; Зв ВД 1: / Зв ВД 2: / Зв УФ: — лаки звороту. Позиції незмінні протягом тиражу.'
        )
    legend_head = pdf_labels.get('legend')
    if not isinstance(legend_head, list) or len(legend_head) != len(LEGEND_HEAD):
        legend_head = LEGEND_HEAD
    else:
        legend_head = list(legend_head)
    def build_story():
        story = []
        for i, t in enumerate(types):
            if i:
                story.append(PageBreak())
            page = [Paragraph((pdf_text(scheme_header(t, by, p, locale), 'bold')), st_title),
                    Paragraph((note_markup()), st_note), Spacer(1, 3 * mm)]
            grid = grid_cells(t, p)
            nr, nc = len(grid), len(grid[0])
            data, style = [], [('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#7F7F7F')),
                               ('VALIGN', (0, 0), (-1, -1), 'MIDDLE')]
            for r in range(nr):
                row = []
                for c in range(nc):
                    if grid[r][c] == EMPTY:              # v3.0.8: порожня позиція неповного аркуша
                        row.append([Paragraph((checked_text('○', 'bold')), st_cellb),
                                    Paragraph((label('empty', 'порожня позиція')), st_cell)])
                        style.append(('BACKGROUND', (c, r), (c, r), colors.HexColor('#EDEDED')))
                        continue
                    x = by[grid[r][c]]
                    fx = effects(x, locale)
                    row.append([Paragraph((checked_text(f"#{x['No']:02d}", 'bold')), st_cellb)]
                               + [Paragraph((pdf_text(f)), st_cell) for f in fx]
                               + ([] if fx else [Paragraph((checked_text('—')), st_cell)]))
                    style.append(('BACKGROUND', (c, r), (c, r), colors.HexColor('#' + foil_fill(x))))
                    ub = uf_border(x)                    # v3.3.4: лице — суцільна, зворот — пунктир, обидві — подвійна
                    if ub == 'face':
                        style.append(('BOX', (c, r), (c, r), 2, colors.HexColor('#2F5597')))
                    elif ub == 'back':
                        style.append(('BOX', (c, r), (c, r), 1.6, colors.HexColor('#2F5597'), 1, (3, 2)))
                    elif ub == 'both':
                        style.append(('BOX', (c, r), (c, r), 0.9, colors.HexColor('#2F5597'), 1, None, 1, 2, 1.6))
                data.append(row)
            cw = min(width / nc, 44 * mm)
            page.append(Table(data, colWidths=[cw] * nc, style=TableStyle(style), hAlign='LEFT'))
            page.append(Spacer(1, 3 * mm))
            leg = [[Paragraph((checked_text(h, 'bold')), st_legb) for h in legend_head]]
            leg += [[Paragraph((pdf_text(v)), st_leg) for v in r] for r in legend_rows(t, by, locale)]
            ratios = [0.034, 0.13, 0.062, 0.072, 0.038, 0.10, 0.075, 0.085, 0.065, 0.055, 0.055, 0.094, 0.135]   # 13 колонок, сума = 1.0 (v3.8.1)
            page.append(Table(leg, colWidths=[width * k for k in ratios], hAlign='LEFT',
                              style=TableStyle([('GRID', (0, 0), (-1, -1), 0.3, colors.HexColor('#BFBFBF')),
                                                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#DDEBF7'))])))
            # будь-яка сітка (багато потоків / деталей у потоці) — зменшується, щоб тип аркуша був на одній сторінці
            story.append(KeepInFrame(width, landscape(A4)[1] - 18 * mm, page, mode='shrink'))
        return story

    if shaper is not None:
        # ReportLab має знати шрифт уже під час створення Paragraph, а набір гліфів відомий лише після шейпінгу всього
        # тексту: перший прохід збирає гліфи (шрифт-заглушка), потім реєструється справжній похідний шрифт.
        shaped[0] = shaped_base + '-ph'
        _register_shaped(shaper, shaped[0], 'Ph' + shaped_base.rsplit('-', 1)[-1])
        build_story()
        shaped[0] = shaped_base + '-final'
        _register_shaped(shaper, shaped[0], 'Sh' + shaped_base.rsplit('-', 1)[-1])
    story = build_story()
    doc.build(story)
    return path

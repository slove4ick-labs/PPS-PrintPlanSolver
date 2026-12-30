"""«Порівняти результати» (v3.0.5): два файли результату PrintPlan_*.xlsx → Compare_*.xlsx.

Листи: «Порівняння» (показники і параметри з листа «Перевірка»), «Деталі» (надруковано / статус по кожній деталі),
«Розкладки» (однакові / нові / зниклі розкладки аркушів і зміна тиражу). Вхідні файли не змінюються.
"""
import re
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font
from engine.i18n_keys import (
    SHEET_LABELS_UK, COLUMN_LABELS_UK, canonicalize_localized_text,
    read_i18n_locale, read_i18n_metadata,
)

YELLOW, RED, GREEN = 'FFF2CC', 'FFC7CE', 'C6EFCE'


def _same_value(a, b):
    if isinstance(a, str) and isinstance(b, str):
        return a.casefold() == b.casefold()
    return a == b


def _canonical_check_value(value, locale):
    if not isinstance(value, str):
        return value
    return canonicalize_localized_text(value, locale)


def _result_maps(workbook):
    sheet_keys, column_keys = read_i18n_metadata(workbook)
    sheets = dict(SHEET_LABELS_UK)
    sheets.update(sheet_keys)
    columns = dict(COLUMN_LABELS_UK)
    columns.update(column_keys)
    return sheets, columns, read_i18n_locale(workbook) or 'uk'


def _column_index(headers, label, sheet, key):
    try:
        return headers.index(label)
    except ValueError as exc:
        raise ValueError(f'Missing column {label!r} ({key}) in sheet {sheet!r}') from exc


def _read(path):
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        sheets, columns, locale = _result_maps(wb)
        need = tuple(sheets[k] for k in ('check', 'summary', 'types'))
        miss = [s for s in need if s not in wb.sheetnames]
        if miss:
            raise ValueError(f'{Path(path).name}: не є результатом Print Plan Solver (немає листів: {", ".join(miss)})')
        check = [
            (canonicalize_localized_text(str(r[0]), locale, sections=('excel_text',)),
             _canonical_check_value(r[1], locale))
            for r in wb[sheets['check']].iter_rows(min_row=2, values_only=True) if r and r[0]
        ]
        ps = list(wb[sheets['summary']].iter_rows(values_only=True))
        summary_ids = {
            'no': 'SummaryNo', 'detail': 'SummaryPart', 'req': 'SummaryRequiredQty',
            'printed': 'SummaryPrintedQty', 'status': 'SummaryStatus',
        }
        summary_headers = list(ps[0])
        h = {key: _column_index(summary_headers, columns[column_id], sheets['summary'], column_id)
             for key, column_id in summary_ids.items()}
        parts = {r[h['detail']]: dict(
            no=r[h['no']], req=r[h['req']], pr=r[h['printed']],
            st=canonicalize_localized_text(r[h['status']], locale)
            if isinstance(r[h['status']], str) else r[h['status']])
                 for r in ps[1:] if r and r[h['detail']]}
        ty = list(wb[sheets['types']].iter_rows(values_only=True))
        type_headers = list(ty[0])
        type_parts_col = _column_index(type_headers, columns['TypeParts'], sheets['types'], 'TypeParts')
        type_sheets_col = _column_index(type_headers, columns['TypeNetSheets'], sheets['types'], 'TypeNetSheets')
        layouts = {}
        for r in ty[1:]:
            if not r or not r[0]:
                continue
            cnt = []
            for line in str(r[type_parts_col] or '').split('\n'):
                m = re.match(r'#\d+ (.+):(\d+)$', line.strip())
                if m:
                    cnt.append((m.group(1), int(m.group(2))))
            key = tuple(sorted(cnt))
            prev = layouts.get(key)
            layouts[key] = (r[0] if not prev else prev[0] + ', ' + r[0],
                            r[type_sheets_col] + (prev[1] if prev else 0))
        return check, parts, layouts
    finally:
        wb.close()


def _sheet(wb, name, head, rows, widths):
    from engine.processor import add_sheet
    return add_sheet(wb, name, head, rows, widths)


def compare_results(path_a, path_b, out_dir):
    """Returns the path of the comparison workbook."""
    if Path(path_a).resolve() == Path(path_b).resolve():
        raise ValueError('Виберіть два різні файли результату')
    ca, pa, la = _read(path_a)
    cb, pb, lb = _read(path_b)
    wb = Workbook()
    wb.remove(wb.active)
    na, nb = Path(path_a).stem, Path(path_b).stem
    rows = []
    skip = ('Контрольна сума', 'Час розрахунку', 'Самоперевірка')
    for i in range(max(len(ca), len(cb))):
        row_a = ca[i] if i < len(ca) else None
        row_b = cb[i] if i < len(cb) else None
        k = row_a[0] if row_a else row_b[0]
        a = row_a[1] if row_a else None
        b = row_b[1] if row_b else None
        diff = (b - a) if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) else (
            '' if _same_value(a, b) else 'змінено')
        rows.append([k, a, b, diff])
    ws = _sheet(wb, 'Порівняння', ['Показник', f'A: {na}', f'B: {nb}', 'Різниця (B − A)'], rows,
                {'Показник': 48, f'A: {na}': 34, f'B: {nb}': 34, 'Різниця (B − A)': 16})
    for r in range(2, ws.max_row + 1):
        k = str(ws.cell(r, 1).value)
        if ws.cell(r, 4).value not in ('', 0, None) and not k.startswith(skip):
            for c in range(1, 5):
                ws.cell(r, c).fill = PatternFill('solid', fgColor=YELLOW)
    prow = []
    for name in list(pa) + [n for n in pb if n not in pa]:
        a, b = pa.get(name), pb.get(name)
        prow.append([(a or b)['no'], name, a['req'] if a else '—', a['pr'] if a else '—', a['st'] if a else 'немає в A',
                     b['req'] if b else '—', b['pr'] if b else '—', b['st'] if b else 'немає в B',
                     (b['pr'] - a['pr']) if a and b else '—'])
    ws = _sheet(wb, 'Деталі', ['№', 'Деталь', 'Замовлено A', 'Надруковано A', 'Статус A', 'Замовлено B', 'Надруковано B',
                               'Статус B', 'Різниця надруковано (B − A)'], prow, {'Деталь': 38, 'Статус A': 24, 'Статус B': 24})
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 9).value not in (0, '0') or not _same_value(
                ws.cell(r, 5).value, ws.cell(r, 8).value):
            for c in range(1, 10):
                ws.cell(r, c).fill = PatternFill('solid', fgColor=YELLOW)
    lrow = []
    for key in list(la) + [k for k in lb if k not in la]:
        a, b = la.get(key), lb.get(key)
        state = ('лише в A' if not b else 'лише в B' if not a else 'однакова розкладка' if a[1] == b[1]
                 else 'та сама розкладка, інший тираж')
        lrow.append(['\n'.join(f'{n}:{c}' for n, c in key), a[0] if a else '—', a[1] if a else '—',
                     b[0] if b else '—', b[1] if b else '—', state])
    ws = _sheet(wb, 'Розкладки', ['Розкладка (деталь:позицій)', 'Тип у A', 'Чистих аркушів A', 'Тип у B', 'Чистих аркушів B',
                                  'Стан'], lrow, {'Розкладка (деталь:позицій)': 60, 'Стан': 30})
    for r in range(2, ws.max_row + 1):
        st = ws.cell(r, 6).value
        color = None if st == 'однакова розкладка' else RED if st == 'лише в A' else GREEN if st == 'лише в B' else YELLOW
        if color:
            for c in range(1, 7):
                ws.cell(r, c).fill = PatternFill('solid', fgColor=color)
    info = wb.create_sheet('Як читати', 0)
    for i, line in enumerate([f'A: {Path(path_a).name}', f'B: {Path(path_b).name}',
                              'Жовтий — значення відрізняється; червоний — розкладка є лише в A; зелений — лише в B.',
                              'Розкладка = набір деталей і позицій на аркуші (порядок позицій не враховується).'], 1):
        info.cell(i, 1, line).font = Font(name='Arial', bold=(i <= 2))
    info.column_dimensions['A'].width = 110
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    path = out / f'Compare_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    wb.save(path)
    wb.close()
    return str(path)

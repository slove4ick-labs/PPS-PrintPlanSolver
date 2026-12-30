"""v3.7.0: перетворення вхідного файла зі старим форматом фольги (колонка Foil: «Срібний __/__») у новий —
дві колонки «Колір фольги» і «Елементи тиснення фольгою». Engine only (без GUI, без мережі).

Вхідний файл НЕ змінюється: результат пишеться новим файлом <ім’я>_foil370.xlsx (через тимчасовий файл і os.replace).
Колір лишається як написано («Срібний»); нормалізацію («срібна») робить сам розрахунок, тому перетворений файл
читається так само, як новий. Рядки, де колір не розпізнано або є зайві слова, повертаються у звіті — їх треба
переглянути вручну (мовчки не виправляються).
Точка входу: convert_file(path, out_dir=None, settings=None) -> dict(xlsx, rows, converted, review).
"""
from pathlib import Path
import os
import uuid

from openpyxl import load_workbook


def convert_file(path, out_dir=None, settings=None):
    from engine import processor as E
    settings = settings or E.default_settings()
    src = Path(path)
    if src.suffix.lower() not in ('.xlsx', '.xlsm'):
        raise ValueError('Підтримуються лише .xlsx / .xlsm')
    out = Path(out_dir) if out_dir else src.parent
    out.mkdir(parents=True, exist_ok=True)
    mats = E.material_registry(settings)
    cols = dict(E.COLUMN_DEFAULTS, **(settings.get('columns') or {}))
    hr = int(settings.get('header_row', 1) or 1)
    sheet = (settings.get('sheets') or {}).get('parts') or 'Parts'
    keep_vba = src.suffix.lower() == '.xlsm'
    wb = load_workbook(src, keep_vba=keep_vba)
    wv = load_workbook(src, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            if len(wb.sheetnames) != 1:
                raise ValueError(f'Відсутній лист «{sheet}»')
            sheet = wb.sheetnames[0]
        ws, wsv = wb[sheet], wv[sheet]
        hkeys = [E.attr_key(E.text(c.value)) if E.text(c.value) else None for c in ws[hr]]
        if E.find_column('FoilColor', hkeys, cols) is not None or E.find_column('FoilElement', hkeys, cols) is not None:
            raise ValueError('Файл уже має колонки нового формату фольги — перетворення не потрібне')
        i = E.find_column('Foil', hkeys, cols)
        if i is None:
            raise ValueError(f'Немає колонки «{cols["Foil"]}» — нічого перетворювати')
        c = i + 1
        values = {r: wsv.cell(r, c).value for r in range(hr + 1, ws.max_row + 1)}
        ws.insert_cols(c + 1)
        ws.cell(hr, c).value = cols['FoilColor']
        ws.cell(hr, c + 1).value = cols['FoilElement']
        ws.cell(hr, c + 1)._style = ws.cell(hr, c)._style
        review, converted = [], 0
        for r, v in values.items():
            color, elem = E.split_legacy_foil(v, mats)
            ws.cell(r, c).value = color
            ws.cell(r, c + 1).value = elem
            if color is None:
                continue
            ws.cell(r, c).number_format = ws.cell(r, c + 1).number_format = '@'
            converted += 1
            mat, known, loose = E.foil_color_norm(color, mats)
            if not known:
                why = (f'схоже на «{loose[0]}», зайві слова «{loose[1]}»' if loose else 'колір не розпізнано')
                review.append([r, E.text(v), color, elem, why])
        target = out / f'{src.stem}_foil370{src.suffix.lower()}'
        if target.exists():
            target = out / f'{src.stem}_foil370_{uuid.uuid4().hex[:6]}{src.suffix.lower()}'
        tmp = target.with_name(f'.{target.stem}.{uuid.uuid4().hex[:6]}.tmp{src.suffix.lower()}')
        wb.save(tmp)
        os.replace(tmp, target)
    finally:
        wb.close()
        wv.close()
    return dict(xlsx=str(target), rows=len(values), converted=converted, review=review)

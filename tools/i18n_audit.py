"""v3.8.1: аудит локалізації результату (лише читання, нічого не змінює).

    python tools/i18n_audit.py <result.xlsx> [--input <вхідний.xlsx>] [--progress <progress.json>]

Показує тексти мовою-джерелом (кирилиця), що лишились у перекладеному результаті
(Excel, PDF, rules.md, summary.json), після вилучення даних клієнта з вхідного файла.
Код виходу: 0 — залишків немає, 1 — є.
"""
import json
import re
import subprocess
import sys
from pathlib import Path

CYR = re.compile(r'[А-Яа-яІіЇїЄєҐґ]')


def customer_values(input_path):
    from openpyxl import load_workbook
    out = set()
    if not input_path:
        return out
    wb = load_workbook(input_path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0:
                continue
            for v in row:
                if isinstance(v, str) and v.strip():
                    out.add(v.strip())
                    out.update(p.strip() for p in re.split(r'[;+]', v) if p.strip())
    wb.close()
    return out


def residual(text, cust):
    t = str(text)
    for c in sorted(cust, key=len, reverse=True):
        if c and c in t:
            t = t.replace(c, ' ')
    t = re.sub(r'«[^«»]*»', ' ', t)
    return bool(CYR.search(t))


def audit(result, input_path=None, progress=None):
    from openpyxl import load_workbook
    cust = customer_values(input_path)
    found = {}
    wb = load_workbook(result)
    for ws in wb.worksheets:
        if ws.title == '__i18n':
            continue
        if CYR.search(ws.title):
            found.setdefault(('sheet-title', ws.title), '')
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and residual(c.value, cust):
                    found.setdefault((ws.title, c.value), c.coordinate)
    wb.close()
    base = Path(result)
    for suffix in ('.rules.md', '.summary.json'):
        f = base.with_suffix(suffix)
        if f.exists():
            for line in f.read_text(encoding='utf-8').splitlines():
                if residual(line, cust):
                    found.setdefault((suffix, line.strip()), '')
    pdf = base.with_suffix('.schemes.pdf')
    if pdf.exists():
        try:
            txt = subprocess.run(['pdftotext', '-layout', str(pdf), '-'], capture_output=True, text=True).stdout
            for line in txt.splitlines():
                if residual(line, cust):
                    found.setdefault(('pdf', line.strip()), '')
        except OSError:
            found.setdefault(('pdf', 'pdftotext недоступний — PDF не перевірено'), '')
    if progress:
        from engine.i18n_keys import translate_text
        loc = json.loads(base.with_suffix('.summary.json').read_text(encoding='utf-8')).get('locale', 'uk') \
            if base.with_suffix('.summary.json').exists() else 'uk'
        for msg in json.loads(Path(progress).read_text(encoding='utf-8')):
            shown = translate_text(loc, ('ui_text', 'gui_text'), msg)
            if residual(shown, cust):
                found.setdefault(('progress', shown), '')
    return found


if __name__ == '__main__':
    root = Path(__file__).resolve().parents[1]
    sys.path.insert(0, str(root))
    args = sys.argv[1:]
    inp = args[args.index('--input') + 1] if '--input' in args else None
    prog = args[args.index('--progress') + 1] if '--progress' in args else None
    f = audit(args[0], inp, prog)
    for (where, text), coord in sorted(f.items(), key=lambda x: str(x[0])):
        print(f'{where}\t{coord}\t{text[:220]!r}')
    print(f'TOTAL: {len(f)}')
    sys.exit(1 if f else 0)

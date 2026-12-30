"""Генерує синтетичні еталонні замовлення (детерміновано, seed) у tests/benchmarks. Запускається один раз розробником."""
import random
from pathlib import Path
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
HDR = ['PartName', 'RequiredQty', 'Colors', 'Lacquer_VD', 'Lacquer_UF', 'Foil', 'Embossing', 'Debossing',
       'К-сть елементів тиснення фольгою', 'Code', 'New Item number']


def save(name, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Parts'
    ws.append(HDR)
    for r in rows:
        ws.append(r + [None] * (len(HDR) - len(r)))
    wb.save(ROOT / 'tests' / 'benchmarks' / name)


def labels(n, seed):
    """«Label printing problem»: однаковий формат, різний вміст, тиражі різного масштабу, лише CMYK."""
    rnd = random.Random(seed)
    return [[f'L{seed}_{i:02d}', rnd.choice([1, 2, 3, 5, 8, 13, 21]) * 1000 + rnd.choice([0, 200, 400, 600])
             , 'CMYK'] for i in range(n)]


def foil(seed):
    rnd = random.Random(seed)
    rows = []
    for i in range(14):
        f = rnd.choice([None, None, 'Срібний листок верх', 'Срібний листок низ', 'Золотий __/__'])
        rows.append([f'F{i:02d}', rnd.choice([4, 6, 8, 12, 20, 40]) * 700, 'CMYK', None, None, f,
                     rnd.choice([None, None, 'Конгрев A']), None, rnd.choice([None, 3, 6, 9]) if f else None])
    return rows


def mixed(seed):
    rnd = random.Random(seed)
    rows = []
    for i in range(12):
        col = rnd.choice(['CMYK', 'CMYK; 186', 'CMYK; 871', 'Black; 485'])
        vd = rnd.choice([None, 'ВД лак матовий', 'ВД лак глянцевий'])
        rows.append([f'M{i:02d}', rnd.choice([3, 5, 9, 15]) * 1000, col, vd])
    return rows


if __name__ == '__main__':
    (ROOT / 'tests' / 'benchmarks').mkdir(parents=True, exist_ok=True)
    save('B1_labels_8.xlsx', labels(8, 1))
    save('B2_labels_15.xlsx', labels(15, 2))
    save('B3_labels_30.xlsx', labels(30, 3))
    save('B4_foil_14.xlsx', foil(4))
    save('B5_pantone_vd_12.xlsx', mixed(5))
    print('ok')

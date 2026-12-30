"""Шаблон вхідного файла (v3.5.0): Excel із прикладами ВСІХ допустимих варіантів значень у кожній колонці + опис умов.

Призначення: передати ШІ (разом з описом), щоб він перетворював таблиці менеджерів у формат, який приймає калькулятор.
Engine only (без GUI, без мережі). Єдине джерело правди — цей модуль і код читання входу (engine.processor.read_input,
engine.precheck.check_input): усі «як прочитано» значення в шаблоні рахує справжній розбір, а не набрані вручну;
перед публікацією шаблон проходить «Перевірку вхідного файла» (помилок 0) і звірку рівнів рядків з її повідомленнями.

Файли пишуться з унікальними іменами через тимчасовий файл і os.replace; вхідні файли програма не змінює.
Точка входу: build_template(out_dir, settings=None) -> dict(xlsx, md, rows, errors, warnings, infos).
"""
from pathlib import Path
from datetime import datetime
import json
import os
import re
import uuid

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

NB = '\u00a0'                                  # нерозривний пробіл (Excel / 1С часто вставляють його в тисячі)
REC = 'Рекомендовано'
INFO = 'Приймається, інформаційне повідомлення'
WARN = 'Приймається з попередженням'
SKIP = 'Рядок пропускається'
LEVELS = (REC, INFO, WARN, SKIP)

FILE_STEM = 'PrintParts_Template_Full'
SHEET_COLS, SHEET_ROWS, SHEET_PARSED, SHEET_RULES = 'Опис_колонок', 'Опис_рядків', 'Розбір_рядків', 'Умови'


def _r(name, qty, note, level=REC, **kw):
    """Рядок-приклад. Ключі kw — внутрішні назви колонок (engine.processor.FIELDS)."""
    d = dict(PartName=name, RequiredQty=qty, note=note, level=level)
    d.update(kw)
    return d


def example_rows(materials, locale='uk'):
    """Рядки-приклади (синтетичні, не реальні замовлення). materials — довідник кольорів фольги (settings → foil_materials)."""
    from engine.i18n_keys import localized_foil_material_label

    A = []
    # ---- 1. Тираж ----
    A += [
        _r('Мінімальний рядок', 5000,
           'Мінімум для рядка: заповнені лише PartName і RequiredQty. Усі інші колонки порожні = «немає» '
           '(без фарб, лаків, фольги, конгреву).'),
        _r('Тираж цілим числом', 12000, 'Тираж — ціле число (рекомендований вигляд).', Colors='CMYK'),
        _r('Тираж текстом із пробілом тисяч', '10 000', 'Текст «10 000» (звичайний пробіл) читається як 10000.',
           Colors='CMYK'),
        _r('Тираж з нерозривним пробілом', '7' + NB + '500',
           'Нерозривний пробіл (U+00A0) у тисячах, як у вивантаженнях 1С / Excel, читається як 7500.', Colors='CMYK'),
        _r('Тираж текстом без пробілів', '12500', 'Тираж, збережений як текст, читається як число.', Colors='CMYK'),
        _r('Тираж із нульовою дробовою частиною', '5000,0',
           '«5000,0» / «5000.0» приймаються (дробова частина нульова) = 5000. Тираж 1,5 — помилка.', Colors='CMYK'),
        _r('Малий тираж', 50, 'Будь-який цілий тираж ≥ 1; програма сама підбирає аркуші й допуск.', Colors='CMYK'),
        _r('Дуже великий тираж', 175200, 'Великі тиражі без обмежень.', Colors='CMYK'),
        _r('Тираж нуль', 0, 'Тираж 0 — рядок пропускається з інформаційним повідомленням (деталь у розрахунок не йде).',
           SKIP, Colors='CMYK'),
    ]
    # ---- 2. Фарби (лице) ----
    A += [
        _r('CMYK скорочено', 8400, '«CMYK» = Cyan + Magenta + Yellow + Black (4 фарби).', Colors='CMYK'),
        _r('CMYK розгорнуто', 8400, 'Те саме чотирма назвами через «;» (регістр не важливий).',
           Colors='Cyan; Magenta; Yellow; Black'),
        _r('Одна фарба', 3000, 'Одна фарба — просто її назва.', Colors='Black'),
        _r('CMYK і один Pantone', 9000, 'Pantone — номер або назва через «;» після CMYK.', Colors='CMYK; 186'),
        _r('Pantone з повною назвою', 15000, 'Назви Pantone можна писати повністю.',
           Colors='Cyan; Magenta; Yellow; Black; Pantone 485 C; Pantone 2985 C'),
        _r('Сім фарб на лиці', 21000, 'Максимум 7 фарб на стороні (CMYK + 3 Pantone = 7). Більше 7 — помилка.',
           Colors='CMYK; 186; 871; 485'),
        _r('Лише Pantone без CMYK', 6000, 'CMYK не обов’язковий: лише спеціальні фарби.',
           Colors='485; 2985; Reflex Blue'),
        _r('Довільний регістр і пробіли', 9000,
           'Зайві пробіли, довільний регістр і кирилична «С» в «871 С» нормалізуються до «871 C».',
           Colors=' cyan ;MAGENTA; Yellow ;black; 871 \u0421'),
        _r('Те саме Pantone латиницею', 9000,
           'Той самий Pantone, але латинською C: програма об’єднує з «871 С» попереднього прикладу (інформаційне повідомлення).',
           INFO, Colors='CMYK; 871 C'),
        _r('Фарби через кому', 4000,
           'Кома замість «;» читається як роздільник, але з попередженням — стандартний роздільник «;».',
           WARN, Colors='Cyan, Magenta, Yellow, Black'),
        _r('Pantone числом у клітинці', 4000, 'Числова клітинка 186 читається як фарба «186».', Colors=186),
        _r('Без фарб, лише лак', 2500, 'Colors може бути порожнім (деталь тільки з лаком / тисненням).',
           Lacquer_VD='ВД лак матовий'),
    ]
    # ---- 3. Зворот ----
    A += [
        _r('Зворот CMYK', 7000, 'До «+» — лице, після «+» — зворот: CMYK на лиці і CMYK на звороті.',
           Colors='CMYK + CMYK'),
        _r('Зворот з Pantone', 10000, 'Окремі переліки фарб лиця і звороту.',
           Colors='CMYK; 186 + CMYK; 871'),
        _r('Зворот лише чорний', 6000, 'Лице CMYK, зворот — одна фарба.', Colors='CMYK + Black'),
        _r('Лише зворот', 3000, 'Лице без фарб, зворот — Black: «+» на початку. Деталь вважається такою, що має зворот.',
           Colors='+ Black'),
        _r('Зворот на сім фарб', 5000, 'Ліміт 7 фарб діє окремо для лиця і для звороту.',
           Colors='CMYK + CMYK; 186; 871; 485'),
        _r('Зайвий плюс', 4000,
           'Другий «+» допустимий, але з попередженням: до першого «+» — лице, ВСЕ після — зворот (як одна сторона).',
           WARN, Colors='CMYK + Black + Cyan'),
    ]
    # ---- 4. Лак ВД ----
    A += [
        _r('Лак ВД 1-ий прогін', 9000, 'Назва лаку довільна; в ній має бути слово «лак» / mat / gloss / uv … (див. умови).',
           Colors='CMYK', Lacquer_VD='ВД лак матовий'),
        _r('ВД-лак 2-ий прогін', 9000, 'Окремий стовпець задає лак другого прогону.',
           Colors='CMYK', Lacquer_VD2='ВД лак глянцевий'),
        _r('ВД лак обидва прогони', 9000, 'Обидва прогони задаються незалежно; назви можуть бути однаковими або різними.',
           Colors='CMYK', Lacquer_VD='ВД лак матовий', Lacquer_VD2='ВД лак глянцевий'),
        _r('Лак ВД на лиці і на звороті', 9000, 'Лак лиця + лак звороту через «+».',
           Colors='CMYK + CMYK', Lacquer_VD='ВД лак матовий + ВД лак глянцевий'),
        _r('ВД-лак 2-ий прогін лише на звороті', 9000, '«+» на початку колонки означає лак тільки на звороті.',
           Colors='CMYK + CMYK', Lacquer_VD2='+ ВД лак глянцевий'),
        _r('Те саме лак з іншим написанням', 9000,
           'Регістр, зайві пробіли і кириличні/латинські двійники не роблять лак іншим: «лак  МАТОВИЙ» = «Лак матовий» '
           '(програма об’єднує, інформаційне повідомлення).', INFO, Colors='CMYK', Lacquer_VD='лак  МАТОВИЙ'),
    ]
    # ---- 5. УФ-лак ----
    A += [
        _r('УФ-лак Glossy', 7000, 'УФ-лак: назва довільна (є слово glossy / mat / uv / уф …).',
           Colors='CMYK', Lacquer_UF='Glossy'),
        _r('УФ-лак Matt', 7000, 'Інший УФ-лак — ці деталі ніколи не стоять на одному аркуші з Glossy.',
           Colors='CMYK', Lacquer_UF='Matt'),
        _r('УФ-лак українською', 7000, 'Назва українською.', Colors='CMYK', Lacquer_UF='УФ лак глянцевий'),
        _r('УФ-лак лице і зворот', 7000, 'УФ-лак лиця + УФ-лак звороту через «+».',
           Colors='CMYK + CMYK', Lacquer_UF='Glossy + Matt'),
        _r('УФ-лак лише на звороті', 7000, 'Лише зворот: «+» на початку.', Colors='CMYK + CMYK', Lacquer_UF='+ Matt'),
        _r('УФ-лак з довільною назвою', 7000, 'Будь-яка назва зі словом-ключем (uv, spot, лак …).',
           Colors='CMYK', Lacquer_UF='UV spot'),
        _r('Лак ВД і УФ-лак разом', 7000, 'ВД і УФ в одному рядку — колонки незалежні.',
           Colors='CMYK', Lacquer_VD='ВД лак матовий', Lacquer_UF='Glossy'),
    ]
    # ---- 6. Фольга: колір і елемент окремими колонками (v3.7.0); усі кольори довідника ----
    # (колір як у джерелі, візерунок / кліше або None, інші колонки, примітка, рівень)
    foil = [
        ('Срібний', '__/__', dict(Embossing='Конгрев CCR', FoilMax=9, Code='00123456', NewItem='5000011679'),
         'Типовий запис: колір «Срібний» → нормалізовано «срібна», візерунок «__/__» — окремою колонкою. Ліміт кліше 9. '
         'Code — текст з початковими нулями.', REC),
        ('Срібний', 'Листок', dict(Debossing='Deboss', FoilMax='10+10', Code=52088049, NewItem=5000011680),
         'Ліміт кліше сумою «10+10» = 20. Code — число без формату (прочитається як текст 52088049). '
         'New Item number — число.', REC),
        ('Срібна', 'Низ Листок + фільтр', dict(FoilMax='1 + 6', Code='AB-2026/17', NewItem='-'),
         '«+» у колонці елементів НЕ ділить на лице / зворот — це одна назва візерунка. «Срібна» = «Срібний» = «срібна». '
         'Ліміт «1 + 6» = 7. «-» = немає.', REC),
        ('СРІБНИЙ', 'ЛИСТОК', dict(FoilMax=8.2),
         'Той самий елемент, що «Срібний» + «Листок», лише інший регістр — об’єднується (інформаційне повідомлення). '
         'Ліміт 8,2 округлюється вниз до 8.', INFO),
        ('Золотий', '__/__', dict(Embossing='Конгрев A', FoilMax=6), 'Золота фольга, той самий візерунок «__/__» — '
         'ІНШИЙ елемент (інша стрічка), ніж срібний «__/__».', REC),
        ('Золотий', 'Листок верх', dict(Debossing='Deboss 2', FoilMax=12),
         'Слова «верх» / «низ» — частина візерунка (різні елементи), на колір не впливають.', REC),
        ('Рожеве золото', None, dict(FoilMax=3),
         'Складений колір: «рожеве золото» розпізнається раніше за «золота». Візерунок порожній — елемент = колір.', REC),
        ('Голограма', 'Логотип', dict(Embossing='Emboss', FoilMax=21), 'Голограма — окремий колір.', REC),
        ('Мідна', None, dict(FoilMax='0,6'),
         'Ліміт «0,6» = 0 після округлення вниз → без обмеження кількості позицій (інформаційне повідомлення).', INFO),
        ('Бронзова', None, dict(FoilMax=0), 'Ліміт 0 = без обмеження кількості позицій.', INFO),
        ('Фольга біла', None, dict(), 'Слово «фольга» в колонці кольору допускається і відкидається.', REC),
        ('Чорна', None, dict(), '', REC),
        ('Червона', None, dict(), 'Різні кольори — різні стрічки: червона і зелена ніколи не стануть однією стрічкою.', REC),
        ('Бордова', None, dict(), '', REC),
        ('Малинова', None, dict(), '', REC),
        ('Рожева', None, dict(), '', REC),
        ('Помаранчева', None, dict(), '', REC),
        ('Жовта', None, dict(), '', REC),
        ('Бурштинова фольга', None, dict(), 'Колір може стояти й перед словом «фольга».', REC),
        ('Зелена', None, dict(), '', REC),
        ('Бірюзова', None, dict(), '', REC),
        ('Блакитна', None, dict(), '', REC),
        ('Синя', None, dict(), '', REC),
        ('Фіолетова', None, dict(), '', REC),
        ('Сіра', None, dict(), '', REC),
        ('Коричнева', None, dict(), '', REC),
        ('Бежева', None, dict(), '', REC),
        ('Перламутрова', None, dict(), '', REC),
        ('Прозора', None, dict(), 'Прозора — окремий колір (на схемі ледь блакитний, не білий).', REC),
        ('Gold', '__/__', dict(), 'Колір англійською.', REC),
        ('Mat', None, dict(),
         'Колір не розпізнано: програма приймає, але вважає ЦІЛЕ значення окремим кольором і видає попередження. '
         'Пишіть колір словом (срібна, золота, зелена …).', WARN),
        ('Срібна матова', None, dict(),
         'Зайве слово в колонці кольору — попередження: «Срібна матова» стає ОКРЕМИМ матеріалом (стрічкою), не «срібна». '
         'Візерунок / кліше пишіть у колонку елементів; інший фініш — додайте в довідник.', WARN),
        ('Срібний', 'Листок НОВЕ', dict(),
         'Позначка «НОВЕ» в елементі — попередження: такий запис — ІНШИЙ елемент (інше кліше), ніж «Листок». '
         'Лишайте її, лише якщо це справді окремий елемент.', WARN),
        ('Срібний', 'Низ Листок + фільтр 30.06.26', dict(),
         'Дата в елементі — попередження: примітки / дати роблять запис іншим елементом. Прибирайте їх.', WARN),
    ]
    covered = set()
    from engine.processor import foil_color_norm
    for color, elem, extra, note, level in foil:
        mat, known, _ = foil_color_norm(color, materials)
        covered.add(mat)
        base = dict(Colors='CMYK', FoilColor=color)
        if elem:
            base['FoilElement'] = elem
        base.update(extra)
        label = color + (f' + {elem}' if elem else '')
        A.append(_r(f'Фольга: {label}', 6000 + 100 * (len(A) % 7),
                    (note + ' ' if note else '') +
                    (f'Колір фольги за довідником: {localized_foil_material_label(mat, locale)}.' if known else ''),
                    level, **base))
    for mat, keys in materials.items():                      # колір, доданий користувачем у settings.json, — теж є в шаблоні
        if mat in covered or not keys:
            continue
        name = keys[0]
        if foil_color_norm(name, materials)[0] == mat:
            A.append(_r(f'Фольга: {name}', 6000,
                        f'Колір «{localized_foil_material_label(mat, locale)}» додано в settings.json → foil_materials; '
                        f'розпізнається за ключем «{keys[0]}».',
                        REC, Colors='CMYK', FoilColor=name))
    # ---- 7. Конгрев, Debossing, ліміт кліше без фольги ----
    A += [
        _r('Лише конгрев', 4200, 'Конгрев — назва елемента-кліше в колонці Embossing.',
           Colors='CMYK', Embossing='Конгрев CCR'),
        _r('Лише Debossing', 4200, 'Debossing — назва в колонці Debossing.', Colors='CMYK', Debossing='Deboss'),
        _r('Конгрев і Debossing разом', 4200, 'Обидві колонки в одному рядку.',
           Colors='CMYK', Embossing='Конгрев B signature', Debossing='Deboss 2'),
        _r('Конгрев з іншим написанням', 4200,
           'Регістр / пробіли не роблять елемент іншим: «конгрев  ccr» = «Конгрев CCR» (інформаційне повідомлення).',
           INFO, Colors='CMYK', Embossing='конгрев  ccr'),
        _r('Ліміт кліше без фольги', 4200,
           'Число в колонці «К-сть елементів тиснення фольгою» діє лише для деталей з фольгою; тут «Колір фольги» порожній — '
           'число ігнорується (інформаційне повідомлення).', INFO, Colors='CMYK', FoilMax=27),
        # v3.10.0: ліміт кліше конгреву
        _r('Конгрев з лімітом кліше', 4200,
           'Колонка «К-сть кліше конгреву» — скільки позицій деталі можна поставити на один аркуш (скільки є кліше конгреву).',
           Colors='CMYK', Embossing='Конгрев CCR', EmbossMax=6),
        _r('Ліміт кліше конгреву без конгреву', 4200,
           'Число в колонці «К-сть кліше конгреву» діє лише для деталей з конгревом; тут Embossing порожній — '
           'число ігнорується (інформаційне повідомлення).', INFO, Colors='CMYK', EmbossMax=4),
    ]
    # ---- 8. Code / New Item number ----
    A += [
        _r('Code текстом із нулями', 3300, 'Code — текст; початкові нулі зберігаються.',
           Colors='CMYK', Code='000123', NewItem='5000011681'),
        _r('Code буквено-цифровий', 3300, 'Будь-який текст: літери, дефіси, слеші.',
           Colors='CMYK', Code='AB-2026/17', NewItem='5000011683'),
        _r('Code числом без формату', 3300, 'Просте число — читається як текст цифр (нулі, яких не було, не додаються).',
           Colors='CMYK', Code=52084704, NewItem='-'),
        _r('Code і New Item порожні', 3300, 'Обидві колонки необов’язкові; у результаті — «—».', Colors='CMYK'),
    ]
    # ---- 9. Індивідуальний допуск ----
    A += [
        _r('Допуск числами', 5500, 'Індивідуальний допуск деталі, %: угору 15 %, униз 3 %.',
           Colors='CMYK', PartTolPlusPct=15, PartTolMinusPct=3),
        _r('Допуск текстом із %', 5500, '«15%» і «3 %» читаються як 15 % і 3 %.',
           Colors='CMYK', PartTolPlusPct='15%', PartTolMinusPct='3 %'),
        _r('Допуск з комою', 5500, '«0,5» = 0,5 % (ЗАВЖДИ відсотки, не частка: 0,5 — це не 50 %).',
           Colors='CMYK', PartTolPlusPct='0,5', PartTolMinusPct='0,5'),
        _r('Допуск нуль', 5500, 'Нуль = ця деталь без допуску (точно в кількість).',
           Colors='CMYK', PartTolPlusPct=0, PartTolMinusPct=0),
        _r('Лише допуск угору', 5500, 'Порожній допуск униз — діє загальний допуск програми.',
           Colors='CMYK', PartTolPlusPct=25),
        _r('Дуже великий допуск угору', 5500,
           'Допуск може бути до 999 999 999 % (фактично без обмеження); униз 100 % і більше — до 1 шт.',
           Colors='CMYK', PartTolPlusPct=999999999, PartTolMinusPct=100),
    ]
    # ---- 10. Складні рядки: заповнені майже всі колонки ----
    A += [
        _r('Усі колонки: лице, зворот, лаки, срібна фольга', 24000,
           'Реалістичний складний рядок: Pantone на лиці й звороті, лаки ВД і УФ на обох сторонах, срібна фольга, конгрев, '
           'Debossing, ліміт кліше, Code, New Item number, індивідуальний допуск.',
           Colors='CMYK; 186 + CMYK; 871', Lacquer_VD='ВД лак матовий + ВД лак глянцевий', Lacquer_UF='Glossy + Matt',
           FoilColor='Срібна', FoilElement='Листок', Embossing='Конгрев CCR', Debossing='Deboss', FoilMax=21, Code='00765432',
           NewItem='5000011690', PartTolPlusPct=10, PartTolMinusPct=3),
        _r('Золота фольга + Pantone + ВД лак 2-ий прогін', 11200,
           'Золота фольга з конгревом, 6 фарб на лиці та окремий другий прогін лаку ВД.',
           Colors='CMYK; 485; 2985', Lacquer_VD2='ВД лак глянцевий', FoilColor='Золотий', FoilElement='__/__', Embossing='Конгрев A', FoilMax='11+10',
           Code='00765433', NewItem='5000011691'),
        _r('Зелена фольга, 7 фарб, УФ-лак лише зі звороту', 16800,
           'Сім фарб на лиці, зелена фольга, УФ-лак лише на звороті.',
           Colors='CMYK; 186; 871; 485 + Black', Lacquer_UF='+ Matt', FoilColor='Зелена', FoilElement='Квітка', FoilMax=4,
           Code='00765434', NewItem=5000011692),
        _r('Лише зворот із лаком і Debossing', 8800,
           'Лице без фарб; усе (фарби, лак ВД, УФ) — лише на звороті; Debossing.',
           Colors='+ CMYK; 186', Lacquer_VD='+ ВД лак матовий', Lacquer_UF='+ Glossy', Debossing='Deboss',
           Code='765435', NewItem='-'),
        _r('Голограма і конгрев без Pantone', 20800,
           'Голографічна фольга, конгрев, лак ВД; допуск лише угору.',
           Colors='CMYK', Lacquer_VD='ВД лак глянцевий', FoilColor='Голограма', Embossing='Emboss', FoilMax=18,
           Code='AB-2026/18', PartTolPlusPct='20%'),
        _r('Ходова деталь: великий тираж, без допуску', 125600,
           'Великий тираж і нульовий допуск (друкується точно в кількість).',
           Colors='CMYK', PartTolPlusPct=0, PartTolMinusPct=0, Code='000999', NewItem='5000011693'),
    ]
    for i, r in enumerate(A, 1):                  # наскрізна нумерація назв: TPL-001, TPL-002 …
        r['PartName'] = f'TPL-{i:03d} ' + r['PartName']
    return A


# ---------------------------------------------------------------- запис Excel ----------------------------------------
HEAD_FILL = PatternFill('solid', fgColor='183B56')
HEAD_FONT = Font(name='Arial', bold=True, color='FFFFFF')
CELL_FONT = Font(name='Arial')
LEVEL_FILL = {REC: 'E2F0D9', INFO: 'DDEBF7', WARN: 'FFF2CC', SKIP: 'EDEDED'}


def _merged_settings(settings):
    from engine import processor as E
    s = E.default_settings()
    for k, v in (settings or {}).items():
        if isinstance(v, dict) and isinstance(s.get(k), dict):
            s[k] = dict(s[k], **v)
        else:
            s[k] = v
    s['parameters'] = dict(E.DEFAULTS)           # шаблон перевіряється за стандартними параметрами, а не поточними налаштуваннями вікна
    s['solver'] = dict(E.SOLVER_DEFAULTS)
    s.setdefault('foil_materials', E.DEFAULT_MATERIALS)
    s['foil_materials'] = E.material_registry(s)
    return s


def _template_text(locale, text):
    from engine.i18n_keys import translate_text
    return translate_text(locale, ('template_text', 'template_values', 'excel_text', 'ui_text'), text)


def _template_sheet_names(locale):
    from engine.i18n_keys import localized_catalog
    labels = localized_catalog(locale).get('template') or {}
    return {
        'columns': str(labels.get('columns_sheet', SHEET_COLS)),
        'rows': str(labels.get('rows_sheet', SHEET_ROWS)),
        'parsed': str(labels.get('parsed_sheet', SHEET_PARSED)),
        'rules': str(labels.get('rules_sheet', SHEET_RULES)),
    }


def _headers(s, locale='uk'):
    from engine import processor as E
    from engine.i18n_keys import localized_columns
    configured = s.get('columns') or {}
    translated = localized_columns(locale)
    out = []
    for key in E.TEMPLATE_FIELDS:       # v3.7.0: без старої Foil
        custom = configured.get(key)
        default = E.COLUMN_DEFAULTS[key]
        # settings.json's Ukrainian defaults are not a user override. Any
        # actual custom label is kept exactly as configured.
        label = custom if custom and custom != default else translated.get(key, default)
        out.append((key, label))
    return out


def _template_settings(s, locale):
    """Settings matching the headers written to the generated input sheet."""
    target = dict(s)
    target['columns'] = dict(s.get('columns') or {})
    for key, label in _headers(s, locale):
        target['columns'][key] = label
    return target


def _localize_example_rows(rows, locale):
    from engine.i18n_keys import is_source_locale
    if is_source_locale(locale):
        return rows
    for row in rows:
        part_name = str(row.get('PartName') or '')
        if part_name.startswith('TPL-') and ' ' in part_name:
            prefix, label = part_name.split(' ', 1)
            row['PartName'] = prefix + ' ' + _template_text(locale, label)
        row['note'] = _template_text(locale, row.get('note') or '')
        # English sample values are accepted aliases.
        for key in ('FoilColor', 'Embossing', 'Debossing', 'Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF'):
            if row.get(key) is not None:
                row[key] = _template_text(locale, row[key])
    return rows


def _write_parts(ws, rows, s, locale='uk'):
    hr = int(s.get('header_row', 1) or 1)
    heads = _headers(s, locale)
    for j, (_, h) in enumerate(heads, 1):
        c = ws.cell(hr, j, h)
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical='center')
    text_cols = {'Code', 'NewItem'}
    for i, row in enumerate(rows):
        rn = hr + 1 + i
        for j, (key, _) in enumerate(heads, 1):
            v = row.get(key)
            if v is None:
                continue
            c = ws.cell(rn, j, v)
            c.font = CELL_FONT
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if key in text_cols and isinstance(v, str):
                c.number_format = '@'
            elif isinstance(v, str) and key in ('RequiredQty', 'PartTolPlusPct', 'PartTolMinusPct', 'FoilMax', 'EmbossMax'):
                c.number_format = '@'
    widths = {'PartName': 46, 'RequiredQty': 13, 'Colors': 34, 'Lacquer_VD': 30, 'Lacquer_VD2': 30, 'Lacquer_UF': 18, 'FoilColor': 18, 'FoilElement': 28,
              'Embossing': 20, 'Debossing': 14, 'FoilMax': 18, 'EmbossMax': 16, 'Code': 14, 'NewItem': 16, 'PartTolPlusPct': 14,
              'PartTolMinusPct': 14}
    for j, (key, _) in enumerate(heads, 1):
        ws.column_dimensions[get_column_letter(j)].width = widths.get(key, 16)
    ws.row_dimensions[hr].height = 32
    ws.freeze_panes = ws.cell(hr + 1, 2)
    ws.auto_filter.ref = f'A{hr}:{get_column_letter(len(heads))}{hr + len(rows)}'


def _sheet_table(wb, name, head, rows, widths, fills=None):
    ws = wb.create_sheet(name)
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical='center')
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.font = CELL_FONT
            c.alignment = Alignment(wrap_text=True, vertical='top')
        if fills and fills[i - 2]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = PatternFill('solid', fgColor=fills[i - 2])
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A2'
    return ws


# ---------------------------------------------------------------- розбір (як прочитав калькулятор) ------------------
def _parse(path, s):
    """Справжній розбір файла: read_input + «Перевірити вхідний файл». Повертає (parts, issues, check)."""
    from engine import processor as E, precheck as PC
    parts, p, issues = E.read_input(path, s)
    check = PC.check_input(path, s)
    return parts, issues, check


def _join(items):
    return ', '.join(items) if items else '—'


def _pct(v):
    """Допуск для листа розбору: 15, 0.5, 999999999 (без наукового запису)."""
    if v is None:
        return '—'
    return str(int(v)) if float(v).is_integer() else f'{v:.6f}'.rstrip('0').rstrip('.')


def _parsed_row(x, locale='uk'):
    from engine import processor as E
    lab = x['ColorLabels']
    return [f"#{x['No']:02d}", x['Row'], x['PartName'], x['RequiredQty'],
            _join([lab[k] for k in x['Colors']]), _join([lab[k] for k in x['BackColors']]),
            x['Lacquer_VD'] or '—', x.get('Lacquer_VD2') or '—',
            x['BackVD'] or '—', x.get('BackVD2') or '—', x['Lacquer_UF'] or '—', x['BackUF'] or '—',
            x.get('FoilColor') or '—', E.foil_color_label(x, locale) or '—', x.get('FoilElement') or '—',
            E.foil_element_label(x, locale) or '—',
            x['Embossing'] or '—', x['Debossing'] or '—',
            x['FoilMax'] if x['FoilMax'] is not None else '—',
            x['EmbossMax'] if x.get('EmbossMax') is not None else '—', x['Code'] or '—', x['NewItem'] or '—',
            _pct(x['PartTolPlusPct']), _pct(x['PartTolMinusPct'])]


PARSED_HEAD = ['№', 'Рядок Excel', 'PartName', 'Тираж прочитано', 'Фарби лице', 'Фарби зворот',
               'ВД лак 1-ий прогін (лице)', 'ВД-лак 2-ий прогін (лице)',
               'ВД лак 1-ий прогін (зворот)', 'ВД-лак 2-ий прогін (зворот)',
               'УФ лице', 'УФ зворот', 'Колір фольги (у файлі)', 'Колір фольги (нормалізовано)',
               'Елементи тиснення фольгою', 'Фольга: елемент-кліше (колір + візерунок)', 'Конгрев', 'Debossing', 'Макс. позицій (кліше)',
               'Макс. позицій (кліше конгреву)', 'Code', 'New Item number', 'Допуск + %', 'Допуск − %']


def _row_messages(rows_spec, check, hr):
    """Повідомлення «Перевірки вхідного файла» по кожному рядку-прикладу: {рядок Excel: [(рівень, текст)]}.
    Повідомлення без номера рядка, але зі списком «(рядки: 21, 30)», приписуються цим рядкам."""
    out = {}
    for lvl, rn, part, msg, hint in check['rows']:
        if isinstance(rn, int):
            out.setdefault(rn, []).append((lvl, msg))
            continue
        m = re.search(r'\(рядки: ([\d, ]+)', str(msg))
        if m:
            for k in re.findall(r'\d+', m.group(1)):
                out.setdefault(int(k), []).append((lvl, msg))
    return out


# ---------------------------------------------------------------- опис умов ----------------------------------------
def _blocks(ctx):
    """Опис умов як список блоків: ('h1'|'h2', текст) / ('p', текст) / ('ul', [рядки]) / ('table', заголовки, рядки)."""
    from engine import processor as E
    from engine.i18n_keys import localized_catalog
    H = ctx['headers']            # {ключ: заголовок}
    locale = ctx.get('locale', 'uk')
    catalog = localized_catalog(locale)
    guide_sheets = ctx.get('guide_sheets') or {
        'columns': SHEET_COLS, 'rows': SHEET_ROWS, 'parsed': SHEET_PARSED, 'rules': SHEET_RULES,
    }
    ver, n_rows, n_parts = ctx['version'], ctx['n_rows'], ctx['n_parts']
    mats = ctx['materials']
    kw = catalog.get('input_keywords', {}).get('lacquer') or ctx['lacquer_words']
    B = []
    B.append(('h1', f'Шаблон вхідного файлу Print Plan Solver {ver} — опис умов формування'))
    B.append(('p', f'Створено {ctx["created"]}. Цей опис і Excel-шаблон «{ctx["xlsx_name"]}» передаються разом. '
                   f'Шаблон — {n_rows} рядків-прикладів у листі «{ctx["sheet"]}»; кожен рядок показує допустимий варіант '
                   f'запису одного або кількох значень. Це не реальне замовлення: назви «TPL-NNN …» вигадані.'))
    B.append(('h2', '1. Завдання (для ШІ-конвертера)'))
    B.append(('p', 'Перетворити таблиці менеджерів (довільні Excel / 1С-вивантаження) у файл у ТОЧНО такому форматі, як лист '
                   f'«{ctx["sheet"]}» цього шаблону. Калькулятор читає лише цей лист; усе інше (ціни, примітки, дати, підсумки) '
                   'йому не потрібне. Не вигадуйте значень, яких немає в джерелі: порожня клітинка означає «немає».'))
    B.append(('ul', [
        f'Одна деталь = один рядок. Назва деталі ({H["PartName"]}) унікальна в межах файла.',
        f'Тираж ({H["RequiredQty"]}) — ціле число штук; сумуйте тиражі лише тоді, коли в джерелі це однакова деталь, і обов’язково '
        'зазначте це у звіті конвертації.',
        'Колонки фарб, лаків, фольги, конгреву заповнюйте за правилами розділу 4; усе, що не розпізнали, лишайте порожнім і '
        'виносьте у звіт «що не вдалося перенести». Не створюйте записів з розділу 8.',
        'Результат — .xlsx із ЗНАЧЕННЯМИ (не формулами), лист «' + ctx['sheet'] + '», заголовки — точно як у шаблоні.',
        'Після створення файла його можна перевірити в калькуляторі кнопкою «Перевірити вхідний файл» — помилок бути не повинно.']))
    B.append(('h2', '2. Як сформовано цей шаблон'))
    B.append(('ul', [
        f'Кожна колонка покрита всіма допустимими формами запису; рядків-прикладів {n_rows}, з них у розрахунок іде {n_parts} '
        '(рядок із тиражем 0 калькулятор пропускає).',
        'Кожен рядок позначено рівнем (лист «' + guide_sheets['rows'] + '»): «' + REC + '» — писати саме так; «' + INFO + '» — приймається, '
        'калькулятор лише повідомляє про нормалізацію; «' + WARN + '» — приймається, калькулятор видає повідомлення (у вікні «Перевірити вхідний файл» — рівень «Попередження» або «Інфо»), '
        'це майже завжди ознака неохайного джерела, так писати не слід; «' + SKIP + '» — у розрахунок не потрапляє.',
        'Помилок (рядків, які калькулятор відхилив би) у шаблоні немає: його перевірено тим самим кодом, що читає реальні файли '
        '(«Перевірити вхідний файл»: помилок 0, попереджень ' + str(ctx['n_warn']) + ', інформаційних ' + str(ctx['n_info']) + '). '
        'Список повідомлень — у розділі 9.',
        'Лист «' + guide_sheets['parsed'] + '» показує, як калькулятор ПРОЧИТАВ кожен рядок (нормалізовані фарби, лаки, колір фольги, Code з нулями): '
        'ці значення порахував справжній розбір, а не набрано вручну.',
        'Формул у шаблоні немає: формулу без збереженого значення (файл збережено не в Excel) калькулятор читає як порожню — для тиражу це помилка, '
        'для інших колонок — порожнє значення з повідомленням.',
        f'Довідник кольорів фольги в шаблоні покрито повністю ({len(mats)} кольорів, розділ 5).',
        'Шаблон не залежить від поточних параметрів розрахунку (допуски, режими мікса): він перевіряється за стандартними параметрами.',
        'Шаблон — набір РІЗНОРІДНИХ прикладів, а не замовлення: він не призначений давати «чистий» розрахунок. Якщо запустити на ньому «Побудувати '
        'план друку», калькулятор покаже порушення допуску і «неможливо розмістити» для рядків з унікальними комбінаціями — це очікувано.']))
    B.append(('h2', '3. Вимоги до файлу'))
    B.append(('ul', [
        'Формат .xlsx або .xlsm (макроси не виконуються); тимчасові файли «~$…» не підходять.',
        f'Лист «{ctx["sheet"]}»; рядок заголовків — {ctx["header_row"]}. Якщо листа з такою назвою немає, але в книзі єдиний лист — '
        'береться він (інформаційне повідомлення); якщо листів кілька — помилка. Лист «Parameters» ігнорується.',
        'Заголовки колонок унікальні (регістр, зайві пробіли і кириличні/латинські двійники літер не розрізняються). '
        'Порядок колонок довільний, зайві колонки ігноруються.',
        'Обов’язкові колонки: ' + ', '.join(H[k] for k in E.FIELDS if k not in E.OPTIONAL_FIELDS) + '. Необов’язкові: '
        + ', '.join(H[k] for k in E.FIELDS if k in E.OPTIONAL_FIELDS) + ' (рекомендовано мати всі).',
        'Повністю порожні рядки пропускаються. Клітинка з помилкою Excel (#N/A, #REF! …) у потрібній колонці — помилка.',
        'Не більше ' + str(ctx['max_parts']) + ' деталей.',
        'Калькулятор вхідний файл не змінює.']))
    B.append(('h2', '4. Правила значень'))
    B.append(('h3', '4.1. Загальні'))
    B.append(('ul', [
        'Порожньо = «немає»: порожня клітинка, «-» або «—».',
        'Пробіли: зайві/нерозривні стискаються до одного, текст нормалізується (Unicode NFKC).',
        'Регістр і кириличні/латинські двійники літер (А В С Е Н І К М О Р Т Х а е і о р с у х) НЕ роблять назви лаків, фольги, '
        'конгреву, Debossing і фарб різними: «871 С» (кирилиця) = «871 C»; «лак  МАТОВИЙ» = «Лак матовий». Назва деталі '
        '(PartName) — навпаки, регістр розрізняється.',
        'Лице / зворот: у колонках ' + ', '.join(H[k] for k in ('Colors', 'Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF')) + ' до першого «+» — лице, '
        'після нього — зворот. Лише зворот — «+» на початку («+ Black»). Фольга на сторони не ділиться (в ній «+» — частина назви).',
        'Відсотки (допуски) — ЗАВЖДИ відсотки: «15», «15%», «0,5» = 0,5 %. Від’ємних чисел у файлі бути не може (напрямок задає назва колонки).']))
    B.append(('h3', '4.2. По колонках'))
    cols = [
        [H['PartName'], 'так', 'Текст (число теж читається як текст). Унікальна; регістр розрізняється; зайві пробіли стискаються.',
         'Порожня назва в непорожньому рядку або повтор назви — ПОМИЛКА (об’єднайте рядки).'],
        [H['RequiredQty'], 'так', 'Ціле число ≥ 0: число, текст «10 000» (пробіл / нерозривний пробіл), «5000,0» (дробова частина нульова). '
         '0 — рядок пропускається.', 'Порожньо, текст, 1,5, від’ємне, формула без збереженого значення — ПОМИЛКА.'],
        [H['Colors'], 'так (може бути порожньою)', 'Фарби через «;» (кома теж, але з попередженням). Перенос рядка в клітинці НЕ є роздільником (розділ 8). «CMYK» = Cyan; Magenta; Yellow; Black. Решта — '
         'Pantone / спеціальні фарби (номер або назва). Лице + зворот через «+». Не більше «Максимум фарб на аркуші» на стороні (стандартно і найбільше — ' + str(E.ABS_MAX_COLORS) + ').',
         'Фарб на стороні більше за «Максимум фарб на аркуші» — ПОМИЛКА (деталь не розміститься). Кома замість «;» і другий «+» — приймаються з повідомленням.'],
        [H['Lacquer_VD'], 'так (може бути порожньою)', 'Лак ВД першого прогону. Лице + зворот через «+».',
         'Значення без слів-ключів лаку (' + ', '.join(kw[:12]) + ' …) — попередження: схоже на примітку.'],
        [H['Lacquer_VD2'], 'так (може бути порожньою)', 'Лак ВД другого прогону. Лице + зворот через «+». Два прогони задаються незалежно.',
         'Значення без слів-ключів лаку (' + ', '.join(kw[:12]) + ' …) — попередження: схоже на примітку.'],
        [H['Lacquer_UF'], 'так (може бути порожньою)', 'Назва УФ-лаку довільна. Лице + зворот через «+».', 'Як для лаку ВД.'],
        [H['FoilColor'], 'ні (порожньо = без фольги)', 'Колір фольги (стрічка) словом: «Срібний», «срібна», «Silver», «Фольга золота». '
         'Програма нормалізує колір за довідником (розділ 5): «Срібний» = «Срібна» = «Silver» → «срібна». У клітинці — лише колір.',
         'Невідомий колір або зайві слова («Срібна матова», «Срібний Листок») — попередження, окремий матеріал цілим значенням.'],
        [H['FoilElement'], 'ні', 'Візерунок / елемент тиснення фольгою (кліше): «__/__», «Листок», «Низ Листок + фільтр». '
         'Елемент-кліше = колір + візерунок: срібний «__/__» і золотий «__/__» — різні елементи. Порожньо — елемент = колір.',
         'Заповнено без кольору — ПОМИЛКА. Примітка / дата («НОВЕ», 30.06.26) — попередження.'],
        [H['Foil'] + ' (старий формат)', 'ні', 'До 3.7.0 — колір і елемент однією назвою («Срібний __/__»). Приймається як раніше, '
         'але в шаблоні не використовується; перетворення — tools/convert_foil_columns.py.',
         'Заповнено разом з колонками кольору / елементів у тому самому рядку — ПОМИЛКА.'],
        [H['Embossing'], 'так (може бути порожньою)', 'Назва елемента конгреву (кліше). Порожньо = без конгреву.', '—'],
        [H['Debossing'], 'ні', 'Назва Debossing (наприклад «Deboss»). Порожньо = без.', '—'],
        [H['FoilMax'], 'ні', 'Скільки позицій цієї деталі можна поставити на один аркуш (скільки є кліше). Ціле, десяткове (вниз), сума «10+10». '
         '0 / порожньо — без обмеження. Діє лише для деталі з фольгою.', 'Текст, від’ємне — ПОМИЛКА. Число без фольги — інформаційне повідомлення.'],
        [H['EmbossMax'], 'ні', 'Скільки позицій цієї деталі можна поставити на один аркуш (скільки є кліше конгреву). Ціле, десяткове (вниз), '
         'сума «10+10». 0 / порожньо — без обмеження. Діє лише для деталі з конгревом.',
         'Текст, від’ємне — ПОМИЛКА. Число без конгреву — інформаційне повідомлення.'],
        [H['Code'], 'ні', 'ТЕКСТ; початкові нулі зберігаються («00123456»). Число без формату читається як текст цифр. Не використовуйте число з числовим форматом з нулів (розділ 8).',
         '—'],
        [H['NewItem'], 'ні', 'Текст або число; виводиться в результаті поруч із деталлю.', '—'],
        [H['PartTolPlusPct'], 'ні', 'Індивідуальний допуск угору для деталі, %. Порожньо — діє загальний допуск програми.',
         'Від’ємне, текст, понад 999 999 999 — ПОМИЛКА.'],
        [H['PartTolMinusPct'], 'ні', 'Індивідуальний допуск униз для деталі, %. Порожньо — діє загальний допуск.', 'Як вище.'],
    ]
    from engine.i18n_keys import is_source_locale
    if not is_source_locale(locale):
        translated_guidance = catalog.get('template_column_guide') or {}
        for row in cols:
            field = next((key for key in E.TEMPLATE_FIELDS if H[key] == row[0]), None)
            if row[0] == H['Foil'] + ' (старий формат)':
                field = 'FoilLegacy'
                row[0] = H['Foil'] + ' (legacy format)'
            if field in translated_guidance:
                row[1:] = translated_guidance[field]
                if field in ('Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF'):
                    row[3] = row[3].format(keywords=', '.join(kw[:12]))
    B.append(('table', ['Колонка', 'Обов’язкова', 'Що писати', 'Що буде при порушенні'], cols))
    B.append(('h3', '4.3. На що впливає кожна колонка (щоб розуміти, чому важлива точність запису)'))
    B.append(('ul', [
        'Фарби: ліміт 7 фарб на сторону; правило «CMYK і Pantone на одному аркуші»; кількість фарб задає норму приладки.',
        'Лаки ВД / УФ: на одному аркуші на кожній стороні один лак ВД і один УФ-лак; різні назви лаків = різні лаки.',
        'Фольга: стрічка (колір) на потік; різні кольори в одному потоці заборонені; різні елементи (колір + візерунок) — різні кліше. '
        'Колір — з колонки «' + H['FoilColor'] + '», візерунок — з «' + H['FoilElement'] + '».',
        'Конгрев і Debossing: правила міксу на аркуші за назвою елемента.',
        'К-сть елементів тиснення фольгою: скільки позицій деталі можливо на одному типі аркуша.',
        'К-сть кліше конгреву: скільки позицій деталі з конгревом можливо на одному типі аркуша.',
        'Допуски: межі кількості деталі; ліміт — для скількох деталей допуск дозволено, задається в програмі.']))
    B.append(('h2', '5. Довідник кольорів фольги (нормалізація колонки «' + H['FoilColor'] + '»)'))
    B.append(('p', 'Колір у колонці «' + H['FoilColor'] + '» зводиться до назви довідника. Ключ шукається ЛИШЕ з початку слова: «біл» знаходиться '
                   'в «біла», але не в «стабільний»; слово «фольга / foil» відкидається. Колір розпізнано, лише якщо ВСЯ клітинка — один '
                   'колір довідника; інакше (невідомий колір, зайві слова) — окремий матеріал цілим значенням з попередженням. '
                   'Перевіряється за порядком таблиці. У старій колонці «' + H['Foil'] + '» колір шукається в назві, як до 3.7.0.'))
    from engine.i18n_keys import localized_foil_material_label
    material_rows = [
        [localized_foil_material_label(material, locale), ', '.join(keywords)]
        for material, keywords in mats.items()
    ]
    B.append(('table', ['Колір', 'Ключові слова (початок слова; UA / EN)'], material_rows))
    B.append(('h2', '6. Що калькулятор НЕ приймає (помилки)'))
    B.append(('ul', [
        'Файл не .xlsx / .xlsm; немає листа «' + ctx['sheet'] + '» (при кількох листах); лист порожній.',
        'Немає обов’язкової колонки; повторюються заголовки.',
        'Порожня або повторна назва деталі.',
        'Елемент тиснення фольгою без кольору фольги; у одному рядку заповнено і стару Foil, і нові колонки фольги.',
        'Тираж: порожній, текст, дробовий, від’ємний, формула без збереженого значення.',
        'Фарб на одній стороні деталі більше за «Максимум фарб на аркуші» (стандартно і не більше 7).',
        'Некоректне значення в «' + H['FoilMax'] + '» або в допусках деталі.',
        'Клітинка з помилкою Excel у потрібній колонці.',
        f'Більше {ctx["max_parts"]} деталей або жодної деталі з тиражем більше нуля.']))
    B.append(('h2', '7. Що приймається з попередженням (краще виправити в джерелі)'))
    B.append(('ul', [
        'Фарби через кому замість «;»; більше одного «+».',
        'Лак / УФ-лак без слова-ключа (схоже на примітку, а не на лак).',
        'Нерозпізнаний колір фольги або зайві слова в колонці кольору; примітка чи дата в елементі фольги.',
        'Стара колонка Foil (колір і елемент однією назвою) — інформаційне повідомлення.',
        'Однакові назви з різним написанням (регістр, пробіли, двійники літер) — об’єднуються з інформаційним повідомленням.']))
    B.append(('h2', '8. Небезпечні записи: калькулятор прочитає їх мовчки, але НЕ так, як задумано'))
    B.append(('p', 'Роздільниками фарб є лише «;» і «,» (кома — з попередженням); лице / зворот ділить лише «+». Усе інше калькулятор вважає '
                   'частиною назви, тому помилки він не побачить (v3.6.7: для «/», «&», «і», «and», відокремлених пробілами, є попередження; '
                   'для переносу рядка — немає). Такі записи в шаблоні НЕ використано — не створюйте їх і в конвертері.'))
    B.append(('table', ['Запис у клітинці', 'Як калькулятор прочитає', 'Як писати правильно'], [
        ['Cyan⏎Magenta⏎Yellow⏎Black (перенос рядка / Alt+Enter)', 'ОДНА фарба «Cyan Magenta Yellow Black» (перенос стискається в пробіл)',
         'Cyan; Magenta; Yellow; Black або CMYK'],
        ['Cyan / Magenta / Yellow / Black (слеш)', 'ОДНА фарба з назвою «Cyan / Magenta / Yellow / Black»', 'Cyan; Magenta; Yellow; Black'],
        ['Cyan і Magenta; Black (союз «і» / «and» / «&» замість «;»)', 'Дві фарби: «Cyan і Magenta» (одна!) та «Black»', 'Cyan; Magenta; Black'],
        ['Pantone 485 C + Pantone 2985 C (плюс між фарбами)', 'Перша — лице, друга — ЗВОРОТ', 'Pantone 485 C; Pantone 2985 C'],
        ['Лак: «ВД + УФ» в одній клітинці Lacquer_VD', '«ВД» — лак лиця, «УФ» — лак ЗВОРОТУ', 'ВД — у колонці Lacquer_VD, УФ — у Lacquer_UF'],
        ['Code: число 4567 із числовим форматом 000000', 'Engine прочитає «004567», але самоперевірка результату (V41 / V45) порівнює з «4567» і покаже хибну ПОМИЛКУ',
         'Писати Code ТЕКСТОМ: 004567'],
        ['Допуск «0,5» у колонці PartTol…', '0,5 % (а не 50 %)', 'Для 50 % писати 50'],
        ['Примітка в колонці фольги / лаку («НОВІ», дата)', 'Частина назви: інший елемент / інший лак (є попередження)', 'Примітки — поза файлом'],
    ]))
    B.append(('h2', '9. Повідомлення калькулятора на цьому шаблоні (так задумано)'))
    B.append(('table', ['Рівень', 'Рядок', 'Деталь', 'Повідомлення'],
              [[r[0], r[1], r[2], r[3]] for r in ctx['check_rows']]))
    B.append(('h2', '10. Порядок роботи ШІ-конвертера'))
    B.append(('ul', [
        'Прочитати таблицю менеджера; визначити, який стовпець відповідає якій колонці шаблону.',
        'Для кожної деталі створити один рядок; PartName узяти з джерела без змін (прибравши зайві пробіли).',
        'Тираж — ціле число; якщо в джерелі кілька рядків однієї деталі — повідомити в звіті (не об’єднувати мовчки).',
        'Фарби: «CMYK» або перелік через «;»; Pantone — номер чи назва; лице і зворот — через «+».',
        'Лаки: ВД і УФ — окремо, з назвою лаку; лице / зворот — через «+».',
        'Фольга: колір словом (срібна / золота / зелена …) — у колонку «' + H['FoilColor'] + '», візерунок / кліше («__/__», «Листок») — '
        'у «' + H['FoilElement'] + '», без дат і приміток; ліміт кліше — в окрему колонку.',
        'Конгрев / Debossing — назва елемента в своїй колонці.',
        'Усе, чого немає в джерелі, лишити порожнім. Нічого не вгадувати.',
        'Зберегти .xlsx зі значеннями; скласти звіт: які рядки/значення не вдалося перенести, які припущення зроблено.']))
    from engine.i18n_keys import is_source_locale
    if not is_source_locale(locale):
        protected = set(H.values()) | set(mats)

        def localize(value):
            if isinstance(value, str):
                return value if value in protected else _template_text(locale, value)
            return value

        localized = []
        for block in B:
            if block[0] == 'table':
                localized.append((block[0], [localize(x) for x in block[1]],
                                  [[localize(x) for x in row] for row in block[2]]))
            elif block[0] == 'ul':
                localized.append((block[0], [localize(x) for x in block[1]]))
            else:
                localized.append((block[0], localize(block[1])))
        B = localized
    return B


def _render_md(blocks):
    out = []
    for b in blocks:
        t = b[0]
        if t == 'h1':
            out += [f'# {b[1]}', '']
        elif t == 'h2':
            out += [f'## {b[1]}', '']
        elif t == 'h3':
            out += [f'### {b[1]}', '']
        elif t == 'p':
            out += [b[1], '']
        elif t == 'ul':
            out += [f'- {x}' for x in b[1]] + ['']
        elif t == 'table':
            esc = lambda v: str(v).replace('|', '\\|').replace('\n', ' ')
            out.append('| ' + ' | '.join(esc(h) for h in b[1]) + ' |')
            out.append('|' + '---|' * len(b[1]))
            out += ['| ' + ' | '.join(esc(c) for c in row) + ' |' for row in b[2]]
            out.append('')
    return '\n'.join(out).rstrip() + '\n'


def _write_blocks(ws, blocks):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 34
    for col in 'BCD':
        ws.column_dimensions[col].width = 52 if col == 'C' else 30
    r = 1
    for b in blocks:
        t = b[0]
        if t in ('h1', 'h2', 'h3'):
            c = ws.cell(r, 1, b[1])
            c.font = Font(name='Arial', bold=True, size={'h1': 14, 'h2': 12, 'h3': 11}[t])
            r += 1
        elif t == 'p':
            ws.cell(r, 1, b[1]).alignment = Alignment(wrap_text=True, vertical='top')
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            ws.row_dimensions[r].height = max(15, 15 * (len(b[1]) // 120 + 1))
            ws.cell(r, 1).font = CELL_FONT
            r += 1
        elif t == 'ul':
            for x in b[1]:
                ws.cell(r, 1, '•  ' + x).alignment = Alignment(wrap_text=True, vertical='top')
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
                ws.row_dimensions[r].height = max(15, 15 * (len(x) // 120 + 1))
                ws.cell(r, 1).font = CELL_FONT
                r += 1
        elif t == 'table':
            for j, h in enumerate(b[1], 1):
                c = ws.cell(r, j, h)
                c.font, c.fill = HEAD_FONT, HEAD_FILL
                c.alignment = Alignment(wrap_text=True, vertical='center')
            r += 1
            for row in b[2]:
                for j, v in enumerate(row, 1):
                    c = ws.cell(r, j, v)
                    c.font = CELL_FONT
                    c.alignment = Alignment(wrap_text=True, vertical='top')
                r += 1
        r += 1


# ---------------------------------------------------------------- побудова ----------------------------------------
def _save_atomic(wb, final):
    tmp = final.with_name(f'.{final.stem}.{uuid.uuid4().hex[:6]}.tmp.xlsx')
    wb.save(tmp)
    os.replace(tmp, final)


def build_template(out_dir, settings=None, stem=None):
    """Створює в out_dir два файли з унікальними іменами: PrintParts_Template_Full_<час>.xlsx і ..._Conditions.md.
    settings — налаштування програми (лист, рядок заголовків, заголовки колонок, довідник фольги беруться звідти).
    stem — лише для готових копій в пакеті (docs/input_template): фіксоване ім’я замість унікального (файли замінюються).
    Повертає dict(xlsx, md, rows, parts, errors, warnings, infos). Будь-яка невідповідність (шаблон не пройшов власну перевірку) —
    RuntimeError, файли не публікуються."""
    from engine import processor as E
    if not str(out_dir or '').strip():
        raise ValueError('Не вибрано папку для шаблону')
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    s = _merged_settings(settings)
    locale = str(s.get('locale') or 'uk').strip().lower()
    template_settings = _template_settings(s, locale)
    guide_sheets = _template_sheet_names(locale)
    hr = int(s.get('header_row', 1) or 1)
    sheet = (s.get('sheets') or {}).get('parts') or 'Parts'
    mats = s['foil_materials']
    rows = _localize_example_rows(example_rows(mats, locale), locale)
    names = [r['PartName'] for r in rows]
    if len(names) != len(set(names)):
        raise RuntimeError('Внутрішня помилка шаблону: повторюються назви деталей')
    if len(rows) > int((s.get('limits') or {}).get('max_parts', 300)):
        raise RuntimeError('Внутрішня помилка шаблону: рядків більше за ліміт max_parts')
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S') + '_' + uuid.uuid4().hex[:4]
    base = stem or f'{FILE_STEM}_{stamp}'
    xlsx = out / f'{base}.xlsx'
    md = out / f'{base}_Conditions.md'
    probe = out / f'.{FILE_STEM}_{stamp}.probe.xlsx'
    try:
        # 1) пробний файл лише з даними — справжній розбір
        wb0 = Workbook()
        wb0.active.title = sheet
        _write_parts(wb0.active, rows, template_settings, locale)
        wb0.save(probe)
        wb0.close()
        parts, issues, check = _parse(probe, template_settings)
    finally:
        probe.unlink(missing_ok=True)
    if check['errors']:
        raise RuntimeError('Шаблон не пройшов перевірку вхідного файла: ' +
                           '; '.join(str(r[3]) for r in check['rows'] if r[0] == 'Помилка')[:300])
    n_qty = sum(1 for r in rows if _qty_positive(r['RequiredQty']))
    if len(parts) != n_qty:
        raise RuntimeError(f'Шаблон: прочитано {len(parts)} деталей замість {n_qty}')
    msgs = _row_messages(rows, check, hr)
    for i, r in enumerate(rows):
        rn = hr + 1 + i
        lv = {m[0] for m in msgs.get(rn, [])}
        if r['level'] == REC and lv:                       # рекомендований запис — калькулятор не має що сказати
            raise RuntimeError(f'Шаблон: рядок {rn} позначено «{REC}», але калькулятор видав повідомлення {sorted(lv)}')
        if r['level'] in (WARN, SKIP) and not lv:
            raise RuntimeError(f'Шаблон: рядок {rn} позначено «{r["level"]}», але калькулятор не видав повідомлення')
    # 2) фінальна книга: дані + описи
    from engine.precheck import LACQUER_WORDS_DEFAULT
    words = s.get('lacquer_keywords') or LACQUER_WORDS_DEFAULT
    by_row = {x['Row']: x for x in parts}
    ctx = dict(version=E.VERSION, created=datetime.now().strftime('%d.%m.%Y %H:%M'), xlsx_name=xlsx.name, sheet=sheet,
               header_row=hr, n_rows=len(rows), n_parts=len(parts), materials=mats, lacquer_words=words,
               locale=locale, guide_sheets=guide_sheets,
               headers=dict({'Foil': (s.get('columns') or {}).get('Foil') or E.COLUMN_DEFAULTS['Foil']},
                            **{k: h for k, h in _headers(s, locale)}), max_parts=int((s.get('limits') or {}).get('max_parts', 300)),
               n_warn=check['warnings'], n_info=sum(1 for r in check['rows'] if r[0] == 'Інфо'),
               check_rows=[[r[0], r[1], r[2], r[3]] for r in check['rows']])
    blocks = _blocks(ctx)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    _write_parts(ws, rows, template_settings, locale)
    wsr = wb.create_sheet(guide_sheets['rules'])
    _write_blocks(wsr, blocks)
    col_rows = [[k, h, _template_text(locale, 'так' if k not in E.OPTIONAL_FIELDS else 'ні')]
                for k, h in _headers(s, locale)]
    _sheet_table(wb, guide_sheets['columns'],
                 [_template_text(locale, x) for x in ['Внутрішній ключ', 'Заголовок у файлі', 'Обов’язкова']],
                 col_rows, [22, 40, 14])
    desc_rows, fills = [], []
    for i, r in enumerate(rows):
        rn = hr + 1 + i
        m = msgs.get(rn, [])
        shown = ('; '.join(f'{_template_text(locale, a)}: {_template_text(locale, b)}' for a, b in m) if m else
                 (_template_text(locale, 'загальне повідомлення про об’єднання однакових назв з різним написанням — «')
                  + guide_sheets['rules'] + _template_text(locale, '», розділ 9')
                  if r['level'] == INFO else '—'))
        desc_rows.append([rn, r['PartName'], _template_text(locale, r['level']),
                          r['note'] or '—', shown])
        fills.append(LEVEL_FILL[r['level']])
    _sheet_table(wb, guide_sheets['rows'],
                 [_template_text(locale, x) for x in
                  ['Рядок Excel', 'PartName', 'Рівень', 'Що показує рядок', 'Повідомлення калькулятора']],
                 desc_rows, [11, 48, 26, 80, 60], fills)
    _sheet_table(wb, guide_sheets['parsed'],
                 [_template_text(locale, x) for x in PARSED_HEAD],
                 [[_template_text(locale, v) if isinstance(v, str) else v for v in _parsed_row(x, locale)]
                  for x in sorted(parts, key=lambda x: x['Row'])],
                 [7, 10, 46, 12, 30, 24, 26, 22, 14, 12, 18, 18, 26, 30, 20, 14, 12, 12, 16, 10, 10])
    tmp_final = out / f'.{FILE_STEM}_{stamp}.final.xlsx'
    try:
        wb.save(tmp_final)
        wb.close()
        # 3) фінальна перевірка саме збереженого файла (з усіма листами)
        parts2, _, check2 = _parse(tmp_final, template_settings)
        if check2['errors'] or len(parts2) != len(parts):
            raise RuntimeError('Шаблон з описовими листами не пройшов перевірку вхідного файла')
        os.replace(tmp_final, xlsx)
    finally:
        tmp_final.unlink(missing_ok=True)
    md_tmp = md.with_name(f'.{md.stem}.{uuid.uuid4().hex[:6]}.tmp')
    md_tmp.write_text(_render_md(blocks), encoding='utf-8')
    os.replace(md_tmp, md)
    return dict(xlsx=str(xlsx), md=str(md), rows=len(rows), parts=len(parts), errors=check['errors'],
                warnings=check['warnings'], infos=sum(1 for r in check['rows'] if r[0] == 'Інфо'))


def _qty_positive(v):
    from engine.processor import number
    try:
        return number(v, 'q', True, 0) > 0
    except ValueError:
        return False

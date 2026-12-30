# Звіт постачання 3.7.0
База: 3.6.7 (підтверджена робоча). Змінено: engine/processor.py (FIELDS / TEMPLATE_FIELDS, header_keys / find_column, foil_color_norm, split_legacy_foil, read_input — нові колонки фольги, VERSION), engine/precheck.py, engine/selfcheck.py (_color_mat, читання нових колонок), engine/input_template.py (приклади й опис фольги), engine/rule_catalog.py (тексти), src/main_gui.py (лише 3 підказки), settings.json (columns), templates/PrintPlan_Input_Template.xlsx, docs/input_template/*, docs/Опис_умов_обробки.*, README_UA.md. Нове: engine/foil_convert.py, tools/convert_foil_columns.py, tests/foil_columns_check.py, input/PrintParts_DEMO_foil370.xlsx, docs/I18N_GAP_ANALYSIS.md. Перевірки — docs/test_report_3.7.0_linux.txt.

# Звіт постачання 3.6.7
База: 3.6.6 (Sonnet). З гілки 3.6.6 Codex перенесено: попередження про роздільники фарб (engine/processor.py, read_input) і діагностику фази B (engine/cpsat_solver.py → «Резерв типів»). Змінено також engine/rule_catalog.py, engine/input_template.py (текст розділу 8), tests/run_tests.py (+2, 1 виправлено), документація. Перевірки — docs/test_report_3.6.7_linux.txt.

# Звіт постачання 3.6.6
База: 3.6.5. Змінено: engine/cpsat_solver.py (нерівності МакКорміка і cap_i·Σn ≥ lo_i в блоці implied_cuts), engine/processor.py (VERSION), engine/rule_catalog.py, tests/run_tests.py (+2), документація. Перевірки — docs/test_report_3.6.6_linux.txt.

# Звіт постачання 3.6.5
База: 3.6.4. Змінено: engine/cpsat_solver.py (вторинні обмеження в solve_group), engine/processor.py (implied_cuts, p['_Cuts'], VERSION), engine/rule_catalog.py, settings.json (+implied_cuts), tests/run_tests.py (+4), документація. Перевірки — docs/test_report_3.6.5_linux.txt.

# Звіт постачання 3.6.4
База: 3.6.3. Змінено: engine/cpsat_solver.py (solve_group(..., blk), _blockers_core), engine/pool.py (blockers_ex, FREE), engine/processor.py (extras: blockers_ex, бюджет у розрахунках, примітка етапу; висновок FREE на листі «Що заважає»; VERSION), engine/rule_catalog.py, tests/run_tests.py (+3), документація. Перевірки — docs/test_report_3.6.4_linux.txt.

# Звіт постачання 3.6.3
База: 3.6.2. Змінено: engine/processor.py (allocate_budget, blockers_time_limit_sec, use_cache = Ні, VERSION), engine/rule_catalog.py, settings.json (+blockers_time_limit_sec, use_cache), src/main_gui.py (підказка кешу), tests/run_tests.py (+5), документація. Перевірки — docs/test_report_3.6.3_linux.txt.

# Звіт постачання 3.6.2
База: 3.6.1. Змінено: engine/cpsat_solver.py (параметр soft — модель порадника), engine/processor.py (advisor на CP-SAT, VERSION), engine/rule_catalog.py, src/main_gui.py (текст попередження), tests/run_tests.py (+4), документація. Перевірки — docs/test_report_3.6.2_linux.txt.

### Звіт постачання 3.6.1
База: 3.6.0. Змінено: engine/variants.py (канонічні параметри), engine/cpsat_solver.py (без запобіжника реального часу), engine/exact_solver.py і engine/timing.py (облік PuLP), processor.py (det_wall_cap_sec, версія), settings.json (+det_wall_cap_sec = 0), main_gui.py (текст попередження), rule_catalog, тести, документація. Перевірки — docs/test_report_3.6.1_linux.txt.

# Звіт постачання 3.5.1
База: 3.5.0 (Windows: 274/275 — тест кнопки шаблону). Змінено лише tests/gui_check.py і документацію; engine — тільки номер версії. Перевірки — docs/test_report_3.5.1_linux.txt.

### Звіт постачання 3.5.0
  
База: канонічна 3.4.0 (підтверджена «подобається інтерфейс»). Змінено: назву поля міксу фольги (підписи), приховано вкладку «Структура даних» (src/main_gui.py), додано engine/input_template.py + кнопку «Шаблон вхідного файлу…», перегенеровано docs/Опис_умов_обробки.*, tools/make_rules_docs.py. Розрахунок не змінено (diff з 3.4.0: engine/processor.py — лише VERSION, текст однієї підказки і SWITCH_LABEL; selfcheck.py — лише назва V15). Windows, EXE, DEBUG, еталони і повний 06_run_tests тут не запускались. Перевірки — docs/test_report_3.5.0_linux.txt.

## Звіт постачання 3.4.0
  
База: канонічна 3.3.6. Додано масштабування (75–200 %, дробовий масштаб Windows без округлення) і сучасний інтерфейс (бічне меню, картки, світла / темна / системна теми) — src/main_gui.py, новий src/ui_theme.py (чистий Python: масштаб, кольори, таблиця стилів). Engine — лише номер версії (diff з 3.3.6). Windows, EXE, DEBUG, еталони і повний набір 06_run_tests тут не запускались. Перевірки — docs/test_report_3.4.0_linux.txt.

# Звіт постачання 3.3.6
База: 3.3.5 (Windows: 251/253 — тест еталона B2 і таймаут cancel_check). Змінено лише автотести, tools/benchmark.py (--baseline) і документацію; engine — тільки номер версії. baseline.json — оновлений користувачем (B2 3 / 5 800). Перевірки — docs/test_report_3.3.6_linux.txt.

# Звіт постачання 3.3.5
База: 3.3.4 (Windows: 255/256, еталони — гірше 0). Змінено лише автотест і документацію; engine — тільки номер версії.

# Звіт постачання 3.3.4
База: 3.3.3. Зміни лише у відображенні схеми (Excel, PDF) і самоперевірці V21 / V45. Розрахунок не змінено. Windows, GUI, EXE тут не запускались. Перевірки — docs/test_report_3.3.4_linux.txt.

# Звіт постачання 3.3.3
База: канонічна 3.3.2. Зміна лише у відображенні лаків ВД / УФ лиця і звороту і в самоперевірці V21 / V46. Розрахунок не змінено. Windows, GUI, EXE тут не запускались.

## Звіт постачання 3.3.2
База: 3.3.0 (Windows: 250/250 автотестів; еталони — B2 гірше: 5 типів замість 4).
Виправлено: tighten_types (план перевірки мінімуму на k − 1 типів приймається), порівняння еталонів за ієрархією,
еталон B3/B5/B6 = фактичні значення 3.3.0 з Windows. Версія 3.3.1 не використовувалась (код не передавався).
Windows, GUI, EXE тут не запускались. Перевірки — docs/test_report_3.3.2_linux.txt.

## Звіт постачання 3.3.0
База: канонічна 3.2.4. Реалізовано погоджені правки: спільний N, канонічна ієрархія критеріїв, чесні статуси,
повна V53, публікація після самоперевірки + скасування лише своїх файлів, відтворюваність звірки, 25 кольорів фольги.
Windows, GUI, EXE тут не запускались. Дані перевірок — docs/test_report_3.3.0_linux.txt.

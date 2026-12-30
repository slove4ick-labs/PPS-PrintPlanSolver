Engine не імпортує GUI. Точка входу: engine.processor.run_processing(input_file, norms_file, output_dir, settings).
Модулі: processor (розрахунок, сценарії), cpsat_solver (OR-Tools CP-SAT), exact_solver (PuLP: HiGHS/CBC, групи, порадник), selfcheck (V01-V50), pdf_export, rule_catalog, variants («Варіанти розрахунку», паралельно), precheck («Перевірити вхідний файл»), compare («Порівняти результати»), input_template («Шаблон вхідного файлу»: Excel-зразок усіх допустимих значень + опис умов; build_template(out_dir, settings)).
Порядок імпорту: OR-Tools раніше за PuLP/highspy (обидва містять HiGHS).
CLI: python -m engine.processor input\PrintParts_DEMO.xlsx --output output
Ліміти часу: SOLVER_LIMITS / solver_config() у processor.py — єдине місце перевірки (GUI лише передає введене).

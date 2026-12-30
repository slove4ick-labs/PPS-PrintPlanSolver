# CURRENT_STATE — Print Plan Solver

* Поточна версія: **3.10.4**. Публічний канал автооновлень: `slove4ick-labs/PPS-PrintPlanSolver`.
* `settings.json` задає `updates.github_repository` як `slove4ick-labs/PPS-PrintPlanSolver`.
* Маніфести локальних і GitHub-оновлень перевіряються Ed25519-підписом; update ZIP додатково перевіряється за SHA-256. Довірений відкритий ключ `e9e1d33d2cee1726` міститься у `engine/update_keys.json`; зашифрований приватний PEM зберігається поза репозиторієм.
* Release workflow готує draft із unsigned update manifest та ZIP. Перед ручним Publish треба офлайн створити `update-manifest.json.sig` і перевірити комплект через `tools/verify_update.py`.
* Snapshot містить `LICENSE`, `NOTICE` і `third_party_licenses/`; внутрішня база знань і користувацькі файли до нього не включені.
* CI запускається GitHub Actions на Windows; публічний PR 3.10.4 очікує перевірки.
* OR-Tools CP-SAT (9.15.6755) ліцензовано Apache-2.0; PuLP 3.3.2 — MIT; HiGHS 1.15.1 — MIT; CBC-бінарник у PuLP 3.3.2 — EPL-1.0. Шрифти в `templates/fonts` зберігають власні ліцензії.
* Алгоритм розкладки, вхідні дані та baseline не змінювалися.

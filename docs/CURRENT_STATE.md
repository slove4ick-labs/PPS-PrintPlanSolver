# CURRENT_STATE — Print Plan Solver

* VERSION: **3.10.3**. Тег `v3.10.3` і реліз ще не створені.
* Публічні примітки до випуску: `docs/RELEASE_NOTES_3.10.3.md`; release workflow читає примітки з `docs/`.
* Публічний snapshot репозиторію `slove4ick-labs/PPS-PrintPlanSolver` підготовлено з перевіреного main без попередньої Git-історії.
* `settings.json` задає `updates.github_repository` як `slove4ick-labs/PPS-PrintPlanSolver`.
* Snapshot містить `LICENSE`, `NOTICE` і `third_party_licenses/`; локальні звіти, внутрішня база знань і користувацькі файли до нього не включені.
* CI запускається GitHub Actions на Windows; актуальний результат доступний у вкладці Actions репозиторію.
* OR-Tools CP-SAT (9.15.6755) ліцензовано Apache-2.0; PuLP 3.3.2 — MIT; HiGHS 1.15.1 — MIT; CBC-бінарник у PuLP 3.3.2 — EPL-1.0. Шрифти в `templates/fonts` зберігають власні ліцензії.
* Алгоритм розкладки, вхідні дані та baseline не змінювалися.

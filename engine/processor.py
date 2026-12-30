"""Print Plan Solver engine v3.0 - offline, headless SSOT.

No GUI imports, no network, no dynamic imports. All layout rules live here.
Entry point: run_processing(input_file, norms_file, output_dir, settings) -> str
"""
from pathlib import Path
from collections import Counter, defaultdict
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from typing import Any
import functools
import sys, json, math, logging, uuid, os, re, unicodedata, difflib, hashlib, time, heapq, copy
import regex as uregex

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.pagebreak import Break
from openpyxl.utils import get_column_letter
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

from engine.rule_catalog import SPECS, PARAM_LABELS
from engine.i18n_keys import (
    YES as YES_CODE,
    NO as NO_CODE,
    EMB_SAME as EMB_SAME_CODE,
    EMB_ONE as EMB_ONE_CODE,
    EMB_ANY as EMB_ANY_CODE,
    DEB_SAME as DEB_SAME_CODE,
    DEB_MIX as DEB_MIX_CODE,
    FC_ONE as FC_ONE_CODE,
    FC_PLAIN as FC_PLAIN_CODE,
    FC_MIXED as FC_MIXED_CODE,
    FC_ANY as FC_ANY_CODE,
    normalize_yes_no,
    normalize_emboss,
    normalize_deboss,
    normalize_foil_cliche,
    normalize_calc_mode,
    EMB_LABELS_UK,
    DEB_LABELS_UK,
    FC_LABELS_UK,
    CALC_LABELS_UK,
    SHEET_LABELS_UK,
    COLUMN_LABELS_UK,
    sheet_label,
    column_label,
    rule_id,
    rule_label,
    localized_rule_label,
    localized_rule_description,
    canonical_foil_material_id,
    localized_foil_material_label,
    I18N_META_SHEET,
    read_i18n_metadata,
    localized_sheets,
    localized_columns,
    available_locales,
    localized_catalog,
    translate_text,
    translate_schema_abbreviations,
    localized_timing_stage,
    plural_count,
    is_rtl,
)
# Import order matters: OR-Tools must be loaded BEFORE PuLP/highspy (both ship HiGHS symbols).
from engine import cpsat_solver, exact_solver  # noqa: E402
from engine import pool as POOL  # noqa: E402  (v3.1.0: пул, кеш, межа, альтернативи)
from engine import timing as TM  # noqa: E402  (v3.6.0: заміри часу етапів)

VERSION = '3.10.4'
# v3.7.0: фольга — дві колонки: «Колір фольги» (FoilColor, нормалізується за довідником) і «Елементи тиснення фольгою»
# (FoilElement, візерунок / кліше). Стара колонка Foil («Срібний __/__» — колір і елемент разом) приймається як раніше.
FIELDS = ['PartName', 'RequiredQty', 'Colors', 'Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF', 'FoilColor', 'FoilElement', 'Foil', 'Embossing',
          'Debossing', 'FoilMax', 'EmbossMax', 'Code', 'NewItem', 'PartTolPlusPct', 'PartTolMinusPct']
OPTIONAL_FIELDS = {'Code', 'NewItem', 'PartTolPlusPct', 'PartTolMinusPct', 'Embossing', 'Debossing', 'FoilMax', 'EmbossMax',
                   'FoilColor', 'FoilElement', 'Foil', 'Lacquer_VD2'}
TEMPLATE_FIELDS = [k for k in FIELDS if k != 'Foil']      # шаблон вхідного файла — лише новий формат фольги
FOIL_NEW = ('FoilColor', 'FoilElement')
# Column header in the input file (settings.json -> columns may override).  PrintParts_*.xlsx format.
COLUMN_DEFAULTS = {k: column_label(k) for k in (
    'PartName', 'RequiredQty', 'Colors', 'Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF', 'Foil', 'Embossing', 'Debossing',
    'FoilMax', 'EmbossMax', 'Code', 'NewItem', 'FoilColor', 'FoilElement', 'PartTolPlusPct', 'PartTolMinusPct',
)}
FIELD_UA = {
    'PartName': 'Деталь', 'RequiredQty': 'Замовлено, шт', 'Colors': 'Фарби (лице)',
    'Lacquer_VD': 'ВД лак 1-ий прогін', 'Lacquer_VD2': 'ВД-лак 2-ий прогін',
    'Lacquer_UF': 'УФ-лак (лице)', 'Foil': 'Фольга (елемент-кліше)', 'Embossing': 'Конгрев', 'Debossing': 'Debossing',
    'FoilColor': 'Колір фольги (як у файлі)', 'FoilElement': 'Елементи тиснення фольгою',
    'FoilMax': 'Макс. позицій на аркуші (фольга)', 'EmbossMax': 'Макс. позицій на аркуші (конгрев)', 'Code': 'Код', 'NewItem': 'New Item number',
    'PartTolPlusPct': 'Допуск угору деталі, %', 'PartTolMinusPct': 'Допуск униз деталі, %',
}


def header_keys(k, cols=None):
    """Return the configured header, the stable key, and every shipped locale alias."""
    h = (cols or {}).get(k) or COLUMN_DEFAULTS[k]
    out = []
    for candidate in [h, k] + [
        localized_columns(locale).get(k)
        for _, locale in available_locales()
    ]:
        if candidate is None:
            continue
        normalized = attr_key(candidate)
        if normalized not in out:
            out.append(normalized)
    return out


def find_column(k, hkeys, cols=None):
    """Індекс (з 0) колонки поля k у списку нормалізованих заголовків або None."""
    for h in header_keys(k, cols):
        if h in hkeys:
            return hkeys.index(h)
    return None
# «A + B» у Colors, обох колонках лаку ВД і Lacquer_UF: до «+» — лице, після «+» — зворот.
# VD_SEPARATE залишається лише для читання старих вхідних файлів.
VD_SEPARATE = 'ВД лак з друком + ВД лак в окремий прогін'
CMYK = {'cyan', 'magenta', 'yellow', 'black'}
YES, NO = 'Дозволено', 'Заборонено'
ABS_MAX_COLORS = 7          # на аркуші не може бути більше 7 фарб (+ окрема секція лаку ВД)
# User parameters — ONLY from the program (GUI tab / settings.json). Tolerances are ALWAYS in percent.
DEFAULTS: dict[str, Any] = dict(
    LongSide=7, ShortSide=3, MaxColorsPerSheet=7, MinSheetsPerType=100,
    CMYKPantoneMix=NO, UFNoneMix=YES, BackNoneMix=YES, VDSeparateMix=NO,
    FoilNoneMix=YES, FoilMaterialMix=YES, FoilClicheMix='Різні елементи фольги + елементи без фольги', EmbossMode='Будь-який мікс',
    DebossMode='Тільки однорідний аркуш',
    TolerancePlusPct=15, ToleranceMinusPct=0, TolPartsMax=3, UseMakereadyNorms='Так',
    MaxTypesPerPart=2,     # v3.0.10: стандартно 2 (v3.0.6: на скількох різних типах аркушів може стояти одна деталь; 0 = без обмеження
    BuyFoilCliches='Ні',   # v3.0.8: Так — ліміт «К-сть елементів тиснення фольгою» не діє (кліше докуповуються)
    BuyEmbossCliches='Ні',  # v3.10.0: Так — ліміт «К-сть кліше конгреву» не діє (кліше конгреву докуповуються)
    AllowPartialSheet='Ні',  # v3.0.8: Так — допускається неповний залишковий аркуш (порожні позиції)
    StockEnabled='Ні')     # v3.0.8: Так — вибрані деталі «на склад» без ліміту допуску вгору (перелік — StockParts)
YN_KEYS = ['BuyFoilCliches', 'BuyEmbossCliches', 'AllowPartialSheet', 'StockEnabled']      # Так / Ні
EMPTY = '∅'                       # порожня позиція неповного аркуша (не деталь; у Counts не входить)
EMPTY_CELL = '○\nпорожня позиція'
STOCK_HI = 10 ** 9                 # «без обмеження» вгору для деталей на склад
INT_KEYS = ['LongSide', 'ShortSide', 'MaxColorsPerSheet', 'MinSheetsPerType', 'TolPartsMax', 'MaxTypesPerPart']
ZERO_OK_KEYS = ('MinSheetsPerType', 'TolPartsMax', 'MaxTypesPerPart')     # 0 — допустиме значення
MIX_KEYS = ['CMYKPantoneMix', 'UFNoneMix', 'BackNoneMix', 'VDSeparateMix',
            'FoilNoneMix', 'FoilMaterialMix']                    # pairwise (sheet-level) switches Дозволено/Заборонено
# Debossing на аркуші: 2 режими.
DEB_SAME, DEB_MIX = 'Тільки однорідний аркуш', 'Разом із деталями без Debossing'
DEB_MODES = [DEB_SAME, DEB_MIX]
# Конгрев на аркуші: 3 режими (pairwise rule). Порядок = від найсуворішого до найвільнішого.
EMB_SAME, EMB_ONE, EMB_ANY = 'Тільки однорідний аркуш', 'Один елемент + без конгреву', 'Будь-який мікс'
EMB_MODES = [EMB_SAME, EMB_ONE, EMB_ANY]
EMB_ALIASES = {'1': EMB_SAME, '2': EMB_ONE, '3': EMB_ANY, 'однорідний': EMB_SAME, 'тільки однорідний': EMB_SAME,
               'один елемент': EMB_ONE, 'будь-який': EMB_ANY, 'мікс': EMB_ANY}
# v3.0.10: «Різні елементи фольги в одному потоці (стовпці)» — 3 режими (було Дозволено / Заборонено).
# Матеріал фольги (колір) у режимах не враховується — для нього окремий перемикач FoilMaterialMix;
# в одному стовпці завжди один матеріал (одна стрічка фольги).
# v3.1.0: 4 режими. FC_MIXED (новий) — різні елементи фольги одного матеріалу в стовпці, але БЕЗ деталей без фольги;
# FC_ANY перейменовано на «Різні елементи фольги + елементи без фольги» (стара назва «Різні елементи фольги» приймається).
FC_ONE, FC_PLAIN = 'У стовпці лише один елемент', 'Один елемент і деталі без фольги'
FC_MIXED, FC_ANY = 'Різні елементи фольги, крім деталей без фольги', 'Різні елементи фольги + елементи без фольги'
FC_MODES = [FC_ONE, FC_PLAIN, FC_MIXED, FC_ANY]
FC_CLOSED = (FC_ONE, FC_MIXED)          # стовпець з фольгою — лише фольга (+ порожні позиції неповного аркуша)
FC_BY_ELEMENT = (FC_ONE, FC_PLAIN)      # одиниця стовпця — елемент (кліше); інакше — матеріал (стрічка)
FC_LEGACY = {'різні елементи фольги': FC_ANY, 'заборонено': FC_ONE, 'дозволено': FC_ANY, 'Заборонено': FC_ONE, 'Дозволено': FC_ANY, 'Заборонено': FC_ONE, 'Дозволено': FC_ANY}
FC_MODE_SET = frozenset(FC_MODES)
TOL_MAX = 999999999                     # v3.1.0: допуск угору / униз до 999 999 999 %
SWITCH_KEYS = MIX_KEYS + ['EmbossMode', 'DebossMode']  # rules that a user switch can relax (blocking table)
PCT_KEYS = ['TolerancePlusPct', 'ToleranceMinusPct']
INTERNAL = dict(PenaltyPower=2)
MACHINE_DEFAULTS: dict[str, Any] = dict(MaxFoilFlows=8, OrientationTrigger='foil')
SOLVER_DEFAULTS = dict(enabled=True, backend='auto', workers=8, group_time_limit_sec=30, advisor_time_limit_sec=10,
                       scenario_time_limit_sec=15, scenario_phase_b_sec=4, price_time_limit_sec=10, price_table=True,
                      scenario_processes=0, pair_scenarios=10, search_enabled='Так',
                       # v3.1.0
                       deterministic='Так', use_cache='Ні', use_pool='Так', blockers_enabled='Так', alt_count=2,
                       alt_tolerance_pct=2,
                       # v3.2.0
                       calc_mode='Середній', lns_time_sec=40,
                       # v3.6.1: запобіжник реального часу у відтворюваному режимі, с на один виклик розв’язувача;
                       # 0 = вимкнено (результат не залежить від швидкості ПК). Лише settings.json, не в програмі
                       det_wall_cap_sec=0,
                       # v3.6.3: «Що заважає» — ліміт на одну перевірку (раніше зашито: min(5, ліміт порадника))
                       blockers_time_limit_sec=10,
                       # v3.6.5: вторинні лінійні обмеження в моделі CP-SAT (Так — стандартно); лише settings.json
                       implied_cuts='Так')
# v3.2.0: режими розрахунку. Ліміти задаються в ДЕТЕРМІНОВАНОМУ часі, кількість потоків CP-SAT — фіксована для режиму,
# а НЕ від ядер процесора: тоді той самий режим дає той самий результат на будь-якому ПК, а слабкий ПК рахує довше,
# але не гірше. Ядра впливають лише на рекомендацію режиму (recommended_mode) і на тривалість.
CALC_MODES = ['Легкий', 'Середній', 'Важкий', 'Ручний']
MODE_PRESETS = {
    'Легкий': dict(workers=4, group_time_limit_sec=10, advisor_time_limit_sec=4, scenario_time_limit_sec=5,
                   scenario_phase_b_sec=2, price_time_limit_sec=4, lns_time_sec=15, alt_count=1, alt_tolerance_pct=2,
                   pair_scenarios=3, scenario_processes=0, blockers_time_limit_sec=4),   # v3.6.0: було 1 (варіанти послідовно — «Легкий» міг бути довшим за «Важкий»)
    'Середній': dict(workers=8, group_time_limit_sec=30, advisor_time_limit_sec=10, scenario_time_limit_sec=15,
                     scenario_phase_b_sec=4, price_time_limit_sec=10, lns_time_sec=40, alt_count=2, alt_tolerance_pct=2,
                     pair_scenarios=10, scenario_processes=0, blockers_time_limit_sec=10),
    'Важкий': dict(workers=16, group_time_limit_sec=120, advisor_time_limit_sec=30, scenario_time_limit_sec=40,
                   scenario_phase_b_sec=10, price_time_limit_sec=30, lns_time_sec=180, alt_count=3, alt_tolerance_pct=3,
                   pair_scenarios=20, scenario_processes=0, blockers_time_limit_sec=20),
}
MODE_KEYS = sorted({k for v in MODE_PRESETS.values() for k in v})
MODE_TIPS = {
    'Легкий': 'Слабкий ПК (до 4 ядер, 8 ГБ ОЗП): короткі ліміти, 4 потоки; варіанти — паралельно, як в інших режимах. Пул розкладок і '
              'доуточнення працюють, тому кількість типів зазвичай та сама, що в «Середньому»; аркушів може бути трохи більше.',
    'Середній': 'Звичайний офісний ПК (4–8 ядер): збалансовано. Стандартно.',
    'Важкий': 'Потужний ПК (8+ ядер, 16+ ГБ): довгі ліміти, 16 потоків, довше доуточнення, 3 альтернативи і більше пар '
              'перемикачів — найкращий результат і більше варіантів; розрахунок у кілька разів довший.',
    'Ручний': 'Усі ліміти й кількості задаєте самі (поля нижче стають активними).',
}


def recommended_mode(cores=None):
    """Рекомендація (не автоперемикання): ≤ 4 ядра — Легкий, ≤ 8 — Середній, більше — Важкий."""
    c = cores or os.cpu_count() or 1
    return 'Легкий' if c <= 4 else 'Середній' if c <= 8 else 'Важкий'
SOLVER_FLAGS = {'deterministic': 'Відтворюваний результат (детермінований режим)', 'use_cache': 'Кеш розв’язків',
                'use_pool': 'Пул розкладок і головна модель вибору', 'blockers_enabled': 'Аналіз «Що заважає»'}
# v3.0.5: «Варіанти розрахунку» — паралельні процеси (0 = авто), кількість пар перемикачів, пошук мінімального N / допуску
SOLVER_EXTRA = {
    'scenario_processes': ('Варіанти: паралельних процесів (0 = авто)', 0, 16),
    'pair_scenarios': ('Варіанти: пар перемикачів, не більше', 0, 45),
    'alt_count': ('Альтернативних розкладок (на групу)', 0, 3),
    'alt_tolerance_pct': ('Альтернативи: аркушів не більше ніж +%', 0, 50),
    'workers': ('Потоків CP-SAT (детермінований режим — фіксовано)', 1, 64),
}
# Time limits of the solvers (seconds): user input in the GUI tab «Розв’язувач і час» or settings.json → solver.
SOLVER_LIMITS = {
    'group_time_limit_sec': ('Основний розрахунок: ліміт на одну групу деталей, с', 2, 3600),
    'advisor_time_limit_sec': ('Порадник «що прибере тип»: ліміт на один варіант, с', 2, 600),
    'scenario_time_limit_sec': ('Варіанти розрахунку: ліміт на одну групу, с', 2, 600),
    'scenario_phase_b_sec': ('Варіанти: доуточнення аркушів після мінімуму типів, с', 1, 600),
    'price_time_limit_sec': ('«Ціна типів»: ліміт на одну кількість типів, с', 2, 600),
    'lns_time_sec': ('Доуточнення 2–3 типів: ліміт на групу, с (0 = вимкнено)', 0, 3600),
    'blockers_time_limit_sec': ('«Що заважає»: ліміт на одну перевірку, с', 1, 600),
}
OBSOLETE_KEYS = ['MinTypesMode', 'MinTypesMaxParts', 'MinTypesMaxPct', 'EmbossNoneMix', 'MaxFoilFlows', 'Motor1Flows', 'MaxFoilSteps', 'FoilMixMode', 'FoilSingle', 'EmbossMixMode',
                 'OverprintPenaltyWeight', 'OverprintPenaltyPower', 'TypeVsOverprintPriority', 'SheetRunMode',
                 'ForbidCMYKOnlyWithPantone', 'UFOnlyMode', 'GridRows', 'GridCols', 'PartsPerSheet']
KNOWN_KEYS = set(DEFAULTS) | set(OBSOLETE_KEYS)
# v3.3.0: усі поширені кольори фольги. Порядок важливий: спершу складні («рожеве золото», «голограма»),
# «блакитна» раніше за «синю». Ключ шукається ЛИШЕ з початку слова (не всередині: «біл» ≠ «стабільний»).
DEFAULT_MATERIALS = {
     "hologram": [
      "голог",
      "holo",
      "райдуж",
      "rainbow",
      "iridescent",
      "перелив"
     ],
     "rose_gold": [
      "рожеве золот",
      "рожевого золот",
      "rose gold",
      "rosegold"
     ],
     "silver": [
      "срібн",
      "silver",
      "хром",
      "chrome",
      "алюмін",
      "aluminium",
      "aluminum"
     ],
     "gold": [
      "золот",
      "gold"
     ],
     "copper": [
      "мідн",
      "copper"
     ],
     "bronze": [
      "бронз",
      "bronze"
     ],
     "white": [
      "біл",
      "white"
     ],
     "black": [
      "чорн",
      "black"
     ],
     "burgundy": [
      "бордов",
      "burgundy",
      "bordeaux",
      "марсал",
      "maroon",
      "вишнев",
      "cherry"
     ],
     "red": [
      "червон",
      "red",
      "scarlet",
      "кармін"
     ],
     "raspberry": [
      "малинов",
      "raspberry",
      "фуксі",
      "fuchsia",
      "magenta"
     ],
     "pink": [
      "рожев",
      "pink"
     ],
     "orange": [
      "помаранч",
      "оранж",
      "orange",
      "морквян"
     ],
     "yellow": [
      "жовт",
      "yellow",
      "лимон",
      "lemon"
     ],
     "amber": [
      "бурштин",
      "янтар",
      "amber"
     ],
     "green": [
      "зелен",
      "green",
      "салат",
      "оливк",
      "olive",
      "смарагд",
      "emerald",
      "м’ят",
      "м'ят",
      "мят",
      "mint",
      "лайм",
      "lime"
     ],
     "turquoise": [
      "бірюз",
      "turquoise",
      "тіфані",
      "tiffany",
      "аквамарин",
      "aqua"
     ],
     "light_blue": [
      "блакит",
      "голуб",
      "light blue",
      "sky blue",
      "небесн"
     ],
     "blue": [
      "син",
      "blue",
      "navy",
      "ультрамарин",
      "сапфір",
      "кобальт",
      "cobalt"
     ],
     "violet": [
      "фіолет",
      "violet",
      "purple",
      "бузков",
      "лілов",
      "lilac",
      "лаванд",
      "lavender",
      "пурпур"
     ],
     "gray": [
      "сір",
      "grey",
      "gray",
      "графіт",
      "graphite",
      "антрацит"
     ],
     "brown": [
      "коричн",
      "brown",
      "шоколад",
      "chocolate",
      "кавов"
     ],
     "beige": [
      "беж",
      "beige",
      "кремов",
      "cream",
      "слонов",
      "ivory",
      "пісочн",
      "sand"
     ],
     "pearl": [
      "перламут",
      "pearl"
     ],
     "transparent": [
      "прозор",
      "transparent",
      "clear",
      "безбарвн"
     ]
}
TRUE_SET = {'дозволено', 'так', 'allowed', 'yes', '1', '1.0', 'true'}
FALSE_SET = {'заборонено', 'ні', 'forbidden', 'no', '0', '0.0', 'false'}
HOMOGLYPHS = str.maketrans('АВСЕНІКМОРТХаеіорсухЅѕЈј', 'ABCEHIKMOPTXaeiopcyxSsJj')
SHEETS = {key: sheet_label(key) for key in SHEET_LABELS_UK}


def i18n_maps(locale='uk'):
    return localized_sheets(locale), localized_columns(locale)


class ProcessingError(Exception):
    def __init__(self, message, result_path=None):
        super().__init__(message)
        self.result_path = result_path


def project_root():
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def default_settings():
    return {'locale': 'uk', 'sheets': {'parts': 'Parts'}, 'header_row': 1,
            'columns': dict(COLUMN_DEFAULTS),
            'parameters': DEFAULTS.copy(), 'machine': MACHINE_DEFAULTS.copy(), 'solver': SOLVER_DEFAULTS.copy(),
            'foil_materials': normalize_foil_materials(DEFAULT_MATERIALS),
            'scenarios': True, 'export_pdf': True, 'limits': {'max_parts': 300},
            'updates': {'manifest_path': '', 'github_repository': ''}}


# ---------------- parsing helpers ----------------

def blank(v):
    return v is None or (isinstance(v, str) and (not v.strip() or v.strip() in ('-', '—')))


def text(v):
    if blank(v):
        return None
    s = re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(v))).strip()
    return None if s.lower() in ('none', 'nan') else s


def color_key(token):
    """«871 С» (кирилиця), «871 C», «871c», «871  C» -> одна фарба."""
    t = unicodedata.normalize('NFKC', token).translate(HOMOGLYPHS)
    return re.sub(r'\s+', '', t).casefold()


def color_label(token):
    t = re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', token).translate(HOMOGLYPHS)).strip()
    t = re.sub(r'(?<=\d)\s*([cCuU])$', lambda m: ' ' + m.group(1).upper(), t)
    return t[:1].upper() + t[1:] if t.lower() in CMYK else t


_NUMBER_SPACE = ' \u00a0\u202f\u2009\u2007'
_NUMBER_TEXT = re.compile(r'^[+-]?\d+(?:[.,]\d+)?$')


def _grouped_integer(value, separator):
    groups = value.split(separator)
    if (not groups or not 1 <= len(groups[0]) <= 3 or not groups[0].isdigit()
            or any(len(group) != 3 or not group.isdigit() for group in groups[1:])):
        return None
    return ''.join(groups)


def _decimal_value(v, name):
    if isinstance(v, bool):
        raise ValueError(f'{name}: логічне значення не є числом')
    if blank(v):
        raise ValueError(f'{name}: порожньо — введіть число')

    if isinstance(v, (int, float, Decimal)):
        try:
            return Decimal(str(v))
        except InvalidOperation as e:
            raise ValueError(f'{name}: некоректне число {v!r}') from e

    value = unicodedata.normalize('NFKC', str(v)).strip()
    sign = ''
    if value[:1] in ('+', '-'):
        sign, value = value[0], value[1:]
    if not value:
        raise ValueError(f'{name}: некоректне число {v!r}')

    if any(char in value for char in _NUMBER_SPACE):
        if not re.fullmatch(r'\d{1,3}(?:[' + re.escape(_NUMBER_SPACE) +
                            r']\d{3})+(?:[.,]\d+)?', value):
            raise ValueError(f'{name}: некоректне групування розрядів у {v!r}')
        value = re.sub(r'[' + re.escape(_NUMBER_SPACE) + r']', '', value)

    has_comma, has_dot = ',' in value, '.' in value
    if has_comma and has_dot:
        decimal_separator = ',' if value.rfind(',') > value.rfind('.') else '.'
        grouping_separator = '.' if decimal_separator == ',' else ','
        integer_part, fraction = value.rsplit(decimal_separator, 1)
        if not fraction.isdigit() or decimal_separator in integer_part:
            raise ValueError(f'{name}: некоректне число {v!r}')
        integer_digits = _grouped_integer(integer_part, grouping_separator)
        if integer_digits is None:
            raise ValueError(f'{name}: некоректне групування розрядів у {v!r}')
        normalized = f'{integer_digits}.{fraction}'
    elif has_comma or has_dot:
        separator = ',' if has_comma else '.'
        count = value.count(separator)
        if count > 1:
            integer_digits = _grouped_integer(value, separator)
            if integer_digits is None:
                raise ValueError(f'{name}: некоректне групування розрядів у {v!r}')
            normalized = integer_digits
        else:
            integer_part, fraction = value.split(separator)
            if not fraction.isdigit() or (integer_part and not integer_part.isdigit()):
                raise ValueError(f'{name}: некоректне число {v!r}')
            if len(fraction) == 3 and 1 <= len(integer_part) <= 3:
                raise ValueError(
                    f'{name}: неоднозначний числовий запис {v!r}: роздільник із трьома '
                    'цифрами може означати десяткову частину або тисячі; використайте '
                    'пробіл для тисяч (наприклад, «1 234»)'
                )
            normalized = f'{integer_part or "0"}.{fraction}'
    else:
        normalized = value

    if not _NUMBER_TEXT.fullmatch(sign + normalized):
        raise ValueError(f'{name}: некоректне число {v!r}')
    try:
        return Decimal(sign + normalized)
    except InvalidOperation as e:
        raise ValueError(f'{name}: некоректне число {v!r}') from e


def number(v, name, integer=False, minimum=0):
    d = _decimal_value(v, name)
    if not d.is_finite():
        raise ValueError(f'{name}: недопустиме значення {v!r}')
    if d < 0 and minimum >= 0:
        raise ValueError(f'{name}: від’ємне значення {v!r} заборонене — вводьте число без мінуса')
    if d < minimum:
        raise ValueError(f'{name}: значення {v!r} менше мінімуму {minimum}')
    if integer and d != d.to_integral_value():
        raise ValueError(f'{name}: потрібне ціле число, введено {v!r}')
    return int(d) if integer else float(d)


def pct(v, name):
    """Допуск ЗАВЖДИ у відсотках: 15, «15%», «0,5» (= 0,5 %). Повертає відсотки (0 ≤ x < 100)."""
    label = PARAM_LABELS.get(name, name)
    if isinstance(v, str):
        s = v.strip()
        if s.endswith('%'):
            s = s[:-1].strip()
        v = s
    try:
        x = float(_decimal_value(v, label))
    except ValueError as e:
        if 'неоднозначний числовий запис' in str(e):
            raise
        raise ValueError(f'{label}: введіть однозначне число відсотків, наприклад 15 або 0,5') from e
    if not math.isfinite(x):
        raise ValueError(f'{PARAM_LABELS.get(name, name)}: введіть число відсотків, наприклад 15 або 0,5')
    if x < 0:                            # напрямок задає назва поля (угору / униз), знак не потрібен
        raise ValueError(f'{PARAM_LABELS.get(name, name)}: вводьте без мінуса (наприклад 5, а не -5) — '
                         f'напрямок уже задано назвою поля')
    if not 0 <= x <= TOL_MAX:
        raise ValueError(f'{PARAM_LABELS.get(name, name)}: допуск має бути від 0 до {TOL_MAX:,} %'.replace(',', ' '))
    return round(x, 6)


def yes_no(v, name, labels=(YES, NO)):
    t = str(v).strip().lower()
    code = normalize_yes_no(v)
    if code == YES_CODE or t in TRUE_SET or t == labels[0].lower():
        return labels[0]
    if code == NO_CODE or t in FALSE_SET or t == labels[1].lower():
        return labels[1]
    raise ValueError(f'{PARAM_LABELS.get(name, name)}: дозволено лише «{labels[0]}» або «{labels[1]}»')


def check_keys(raw):
    """Unknown keys -> (fixed raw, warnings). A key that differs only by Cyrillic look-alike letters is accepted."""
    out, warns = {}, []
    for k, v in raw.items():
        if k in KNOWN_KEYS:
            out[k] = v
            continue
        fixed = unicodedata.normalize('NFKC', k).translate(HOMOGLYPHS).strip()
        if fixed in KNOWN_KEYS:
            out[fixed] = v
            warns.append([f'Параметр «{k}» містить кириличні літери — прийнято як «{fixed}»',
                          'Виправте назву параметра на листі Parameters'])
            continue
        near = difflib.get_close_matches(fixed, sorted(KNOWN_KEYS), n=1, cutoff=0.6)
        hint = f'Можливо, мали на увазі «{near[0]}» ({PARAM_LABELS.get(near[0], "застарілий")}).' if near else 'Перевірте назву.'
        warns.append([f'Невідомий параметр «{k}» = {v!r} проігноровано', hint + ' Застосовано стандартне значення.'])
    return out, warns


def migrate(raw):
    """Old keys (v2.0-2.3) -> current keys. Returns (raw, list of obsolete keys found)."""
    raw = dict(raw)
    if blank(raw.get('EmbossMode')) and not blank(raw.get('EmbossNoneMix')):
        # v2.9.3 і раніше: Дозволено = будь-які кліше разом і з деталями без конгреву; Заборонено = лише з / лише без
        t = str(raw['EmbossNoneMix']).strip().lower()
        raw['EmbossMode'] = EMB_ANY if t in TRUE_SET else EMB_SAME
    if blank(raw.get('FoilNoneMix')) and not blank(raw.get('EmbossMixMode')):
        raw['FoilNoneMix'] = raw['EmbossMixMode']
    if not blank(raw.get('FoilMixMode')) and str(raw['FoilMixMode']).strip() in ('1', '1.0'):
        raw.setdefault('FoilMaterialMix', NO)
        raw.setdefault('FoilNoneMix', NO)
    if blank(raw.get('CMYKPantoneMix')) and not blank(raw.get('ForbidCMYKOnlyWithPantone')):
        raw['CMYKPantoneMix'] = NO if str(raw['ForbidCMYKOnlyWithPantone']).strip() in ('1', '1.0') else YES
    if blank(raw.get('UFNoneMix')) and not blank(raw.get('UFOnlyMode')):
        raw['UFNoneMix'] = NO if str(raw['UFOnlyMode']).strip() in ('1', '1.0') else YES
    if not blank(raw.get('FoilClicheMix')):              # v3.0.10: Дозволено / Заборонено → 3 режими
        code = normalize_foil_cliche(raw['FoilClicheMix'])
        if code:
            raw['FoilClicheMix'] = code
    for k in MIX_KEYS + YN_KEYS + ['UseMakereadyNorms']:
        if not blank(raw.get(k)):
            code = normalize_yes_no(raw[k])
            if code:
                raw[k] = code
    if not blank(raw.get('EmbossMode')):
        code = normalize_emboss(raw['EmbossMode'])
        if code:
            raw['EmbossMode'] = code
    if not blank(raw.get('DebossMode')):
        code = normalize_deboss(raw['DebossMode'])
        if code:
            raw['DebossMode'] = code
    return raw, [k for k in OBSOLETE_KEYS if not blank(raw.get(k))]


def finalize(p):
    """Derived internal values; call after any change of user parameters."""
    p['_tp'], p['_tm'] = p['TolerancePlusPct'] / 100, p['ToleranceMinusPct'] / 100
    p['PartsPerSheet'] = p['LongSide'] * p['ShortSide']
    p['FoilFlowLimit'] = min(p['LongSide'], p['MaxFoilFlows'])
    return p


def resolve_parameters(raw, settings):
    raw, key_warns = check_keys(raw)
    old_emb = blank(raw.get('EmbossMode')) and not blank(raw.get('EmbossNoneMix'))
    raw, notes = migrate(raw)
    if old_emb:
        key_warns.append([f'Старий параметр EmbossNoneMix = {raw["EmbossNoneMix"]} перетворено: '
                          f'«{PARAM_LABELS["EmbossMode"]}» = «{raw["EmbossMode"]}»',
                          f'З v2.9.4 конгрев має 3 режими. Стандартно — «{EMB_ONE}». Замініть рядок EmbossNoneMix на '
                          f'EmbossMode (templates\\PrintPlan_Input_Template.xlsx)'])
    p = DEFAULTS.copy()
    p.update({k: v for k, v in raw.items() if k in p and not blank(v)})     # raw: tests / CLI overrides only
    gui, _ = migrate(settings.get('parameters', {}))                          # v3.0: parameters ONLY from the program
    p.update({k: v for k, v in gui.items() if k in p and not blank(v)})
    for k in INT_KEYS:
        p[k] = number(p[k], PARAM_LABELS.get(k, k), True, 0 if k in ZERO_OK_KEYS else 1)
    if p['MaxColorsPerSheet'] > ABS_MAX_COLORS:
        raise ValueError(f'{PARAM_LABELS["MaxColorsPerSheet"]}: не більше {ABS_MAX_COLORS} (на аркуші не може бути більше 7 фарб)')
    for k in MIX_KEYS:
        p[k] = yes_no(p[k], k)
    p['FoilClicheMix'] = foil_cliche_mode(p['FoilClicheMix'])
    key_warns += normalize_conflicts(p)                   # v3.2.0
    p['EmbossMode'] = emboss_mode(p['EmbossMode'])
    p['DebossMode'] = deboss_mode(p['DebossMode'])
    p['UseMakereadyNorms'] = yes_no(p['UseMakereadyNorms'], 'UseMakereadyNorms', ('Так', 'Ні'))
    for k in YN_KEYS:
        p[k] = yes_no(p[k], k, ('Так', 'Ні'))
    p['StockParts'] = stock_list(settings)
    if p['LongSide'] < p['ShortSide']:
        p['LongSide'], p['ShortSide'] = p['ShortSide'], p['LongSide']
    for k in PCT_KEYS:
        p[k] = pct(p[k], k)
        if 0 < p[k] < 1:
            key_warns.append([f'{PARAM_LABELS[k]} = {p[k]:g} % (менше 1 %)',
                              f'Допуск завжди у відсотках. Якщо мали на увазі {p[k] * 100:g} %, введіть {p[k] * 100:g}.'])
    m: dict[str, Any] = MACHINE_DEFAULTS.copy()
    m.update({k: v for k, v in settings.get('machine', {}).items() if k in m and not blank(v)})
    m['MaxFoilFlows'] = number(m['MaxFoilFlows'], 'machine.MaxFoilFlows', True, 0)
    if m['OrientationTrigger'] not in ('foil', 'emboss', 'any'):
        raise ValueError('machine.OrientationTrigger: foil / emboss / any')
    p.update(m)
    if p['LongSide'] * p['ShortSide'] > 200:
        raise ValueError('Сітка завелика (більше 200 позицій)')
    p['_Notes'], p['_KeyWarns'] = notes, key_warns
    return finalize(p)


def stock_list(settings):
    """v3.0.8: перелік деталей «на склад» (назви PartName) з settings → parameters → StockParts."""
    raw = (settings.get('parameters') or {}).get('StockParts') or []
    if isinstance(raw, str):
        raw = re.split(r'[;\n]', raw)
    if not isinstance(raw, (list, tuple, set, frozenset)):
        raise ValueError(f'{PARAM_LABELS["StockParts"]}: очікується перелік назв деталей')
    return frozenset(t for t in (text(v) for v in raw) if t)


def foil_cliche_mode(v):
    """v3.0.10: 3 режими. Старі значення: Заборонено → «У стовпці лише один елемент», Дозволено → «Різні елементи фольги»."""
    code = normalize_foil_cliche(v)
    if code:
        return FC_LABELS_UK[code]
    t = re.sub(r'\s+', ' ', str(v)).strip().lower()
    for m in FC_MODES:
        if t == m.lower():
            return m
    if t in FC_LEGACY:
        return FC_LEGACY[t]
    alias = {'1': FC_ONE, '1.0': FC_ONE, '2': FC_PLAIN, '2.0': FC_PLAIN, '3': FC_ANY, '3.0': FC_ANY,
             '4': FC_MIXED, '4.0': FC_MIXED}
    if t in alias:
        return alias[t]
    if t in FALSE_SET:
        return FC_ONE
    if t in TRUE_SET:
        return FC_ANY
    raise ValueError(f'{PARAM_LABELS["FoilClicheMix"]}: допустимо «{FC_ONE}», «{FC_PLAIN}», «{FC_MIXED}» або '
                     f'«{FC_ANY}» (або 1 / 2 / 4 / 3)')


def _num0(v):
    try:
        value = str(v).strip()
        if value.endswith('%'):
            value = value[:-1].strip()
        return float(_decimal_value(value or '0', 'число'))
    except ValueError:
        return None


def option_conflicts(params):
    """v3.2.0 (SSOT для GUI): які значення перемикачів і які поля НЕ мають сенсу за поточних інших параметрів.
    Повертає dict(values={ключ: {значення: причина}}, fields={ключ: причина}). GUI робить їх тьмяними з підказкою;
    engine (resolve_parameters) нормалізує такі комбінації до рівнозначних з повідомленням."""
    vals, fields = {}, {}
    if str(params.get('FoilNoneMix', YES)).strip().lower() in FALSE_SET:
        why = ('«{0}» = Заборонено: на аркуші з фольгою немає деталей без фольги, тому режим з деталями без фольги '
               'в стовпці неможливий (діє як «{1}»)')
        vals['FoilClicheMix'] = {
            FC_PLAIN: why.format(PARAM_LABELS['FoilNoneMix'], FC_ONE),
            FC_ANY: why.format(PARAM_LABELS['FoilNoneMix'], FC_MIXED),
        }
    n = _num0(params.get('TolPartsMax', 0))
    tp, tm = _num0(params.get('TolerancePlusPct', 0)), _num0(params.get('ToleranceMinusPct', 0))
    if n == 0:
        why = (f'«{PARAM_LABELS["TolPartsMax"]}» = 0: усі деталі друкуються точно в кількість, допуск не застосовується '
               f'(надлишок «на склад» від допуску не залежить)')
        fields['TolerancePlusPct'] = fields['ToleranceMinusPct'] = why
    elif tp == 0 and tm == 0:
        fields['TolPartsMax'] = 'Допуск угору і униз = 0 %: жодна деталь не може відхилятися, тому N не діє'
    return dict(values=vals, fields=fields)


def normalize_conflicts(p):
    """Рівнозначна заміна суперечливих комбінацій (з повідомленням). Результат розрахунку не змінюється."""
    notes = []
    if p.get('FoilNoneMix') == NO and p.get('FoilClicheMix') in (FC_PLAIN, FC_ANY):
        new = FC_ONE if p['FoilClicheMix'] == FC_PLAIN else FC_MIXED
        notes.append([f'«{PARAM_LABELS["FoilClicheMix"]}» = «{p["FoilClicheMix"]}» суперечить «{PARAM_LABELS["FoilNoneMix"]}» '
                      f'= Заборонено — застосовано рівнозначне «{new}»',
                      'На аркуші з фольгою немає деталей без фольги. Виберіть режим у вкладці «Фольга і тиснення»'])
        p['FoilClicheMix'] = new
    return notes


def fc_mode(p):
    v = p.get('FoilClicheMix', FC_ANY)
    if v in FC_MODE_SET:                 # v3.6.0: швидкий шлях — значення вже канонічне (раніше regex на кожен виклик,
        return v                         # ~60 тис. разів за евристику демо-замовлення)
    try:
        return foil_cliche_mode(v)
    except ValueError:
        return FC_ANY


def emboss_mode(v):
    code = normalize_emboss(v)
    if code:
        return EMB_LABELS_UK[code]
    t = re.sub(r'\s+', ' ', str(v)).strip()
    for m in EMB_MODES:
        if t.lower() == m.lower():
            return m
    if t.lower().rstrip('.0') in EMB_ALIASES:
        return EMB_ALIASES[t.lower().rstrip('.0')]
    if t.lower() in EMB_ALIASES:
        return EMB_ALIASES[t.lower()]
    raise ValueError(f'{PARAM_LABELS["EmbossMode"]}: допустимо «{EMB_SAME}», «{EMB_ONE}» або «{EMB_ANY}» (або 1 / 2 / 3)')


def deboss_mode(v):
    code = normalize_deboss(v)
    if code:
        return DEB_LABELS_UK[code]
    t = re.sub(r'\s+', ' ', str(v)).strip().lower()
    for m in DEB_MODES:
        if t == m.lower():
            return m
    if t in ('1', '1.0', 'однорідний', 'тільки однорідний'):
        return DEB_SAME
    if t in ('2', '2.0', 'разом', 'мікс', 'дозволено'):
        return DEB_MIX
    raise ValueError(f'{PARAM_LABELS["DebossMode"]}: допустимо «{DEB_SAME}» або «{DEB_MIX}» (або 1 / 2)')


def check_gui_parameters(params, settings=None):
    """Validation of the GUI tab values by the SAME rules as the run (SSOT). Raises ValueError with a clear text."""
    s = dict(settings or {}, parameters=dict(params))
    return resolve_parameters({}, s)


def attr_key(v):
    """«Лак матовий», «лак  Матовий», «Лaк матовий» (латинська a) -> один ключ."""
    return re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', v).casefold().translate(HOMOGLYPHS)).strip().casefold()


_NON_ALPHA_SCRIPT = re.compile(r'[\u0590-\u08FF\u0900-\u0DFF\u0E00-\u0EFF\u1100-\u11FF\u3040-\u30FF\u3400-\u9FFF\uAC00-\uD7AF]')


def _derived_foil_keywords(catalog):
    """v3.9.0: ключові слова кольорів із перекладених назв (foil_material_labels): вхідні дані можуть бути мовою
    користувача. Латиниця/кирилиця/грецька — від 3 символів (щоб «or» не збігалось із «orange»); інші
    писемності — від 1."""
    out = {}
    for mat, label in (catalog.get('foil_material_labels') or {}).items():
        if mat == 'unknown' or not isinstance(label, str):
            continue
        word = label.strip().lower()
        if not word or (len(word) < 3 and not _NON_ALPHA_SCRIPT.search(word)):
            continue
        out.setdefault(canonical_foil_material_id(mat), []).append(word)
    return out


def _locale_foil_keywords():
    """v3.8.1: ключові слова кольорів фольги з мовних пакетів (locales/*.json → foil_material_keywords) +
    v3.9.0: похідні від назв кольорів. Вхідні дані не залежать від мови інтерфейсу, тому діють ключі всіх пакетів;
    settings.json має пріоритет (його ключі йдуть першими)."""
    out = {}
    try:
        for _, code in available_locales():
            catalog = localized_catalog(code)
            explicit = {canonical_foil_material_id(m): w for m, w in (catalog.get('foil_material_keywords') or {}).items()}
            derived = _derived_foil_keywords(catalog)
            for mat in list(dict.fromkeys(list(explicit) + list(derived))):
                bucket = out.setdefault(mat, [])
                bucket += [w for w in explicit.get(mat, []) + derived.get(mat, [])
                           if isinstance(w, str) and w.strip() and w not in bucket]
    except Exception:
        logging.getLogger('PrintPlan.i18n').debug('foil keywords from locales failed', exc_info=True)
    return out


def normalize_foil_materials(materials):
    """Canonicalize built-in material keys while preserving custom material keys and keywords."""
    normalized = {}
    for key, keywords in materials.items():
        material_id = canonical_foil_material_id(key)
        target = normalized.setdefault(material_id, [])
        for keyword in keywords:
            if keyword not in target:
                target.append(keyword)
    return normalized


def material_registry(settings=None):
    materials = (settings or {}).get('foil_materials') or DEFAULT_MATERIALS
    normalized = normalize_foil_materials(materials)
    # v3.8.1: + ключові слова кольорів з мовних пакетів (лише для кольорів, що вже є в довіднику;
    # порядок перевірки кольорів не змінюється, ключі settings.json ідуть першими)
    for material_id, keywords in _locale_foil_keywords().items():
        if material_id not in normalized:
            continue
        target = normalized[material_id]
        for keyword in keywords:
            if keyword not in target:
                target.append(keyword)
    return normalized


def with_overrides(p, ov):
    q = dict(p)
    q.update(ov)
    return finalize(q)


def with_budget(p, n):
    """v3.6.0: параметри групи з власним бюджетом N (раніше 6 копій «with_overrides + _Norms»; _Norms і так
    копіюється разом з p)."""
    return with_overrides(p, {'TolPartsMax': max(0, n)})


@functools.lru_cache(maxsize=None)
def _cached_rx(pattern):
    """v3.9.0: ключових слів кольорів фольги багато (усі мовні пакети) — регулярні вирази компілюються один раз."""
    return uregex.compile(pattern)


def _mat_hit(low, key):
    """Ключ на ПОЧАТКУ слова (v3.3.0): «біл» знаходить «білий», але не «стабільний»; «red» — не «sacred»."""
    return _cached_rx(r"(?<![\p{L}\p{M}\p{N}\p{Pc}'’])" + uregex.escape(key.casefold())).search(low) is not None


def _mat_low(v):
    """Нижній регістр без заміни кирилиці на латиницю (ключі кольорів — кирилицею і латиницею)."""
    return re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(v or ''))).strip().casefold()


def material_known(foil, materials):
    materials = normalize_foil_materials(materials)
    low = _mat_low(foil)
    return any(_mat_hit(low, k) for keys in materials.values() for k in keys)


def foil_material(foil, materials):
    """Колір (матеріал) фольги — одна стрічка. v3.3.0: нерозпізнана назва = окремий колір ЦІЛОЮ назвою (раніше —
    за першим словом: «Фольга зелена» і «Фольга червона» ставали одним «кольором» «фольга»)."""
    if foil is None:
        return None
    materials = normalize_foil_materials(materials)
    low = _mat_low(foil)
    for mat, keys in materials.items():
        if any(_mat_hit(low, k) for k in keys):
            return mat
    return low


# v3.7.0: окрема колонка «Колір фольги». Службові слова «фольга / foil» кольором не є і відкидаються.
_FOIL_WORD = uregex.compile(
    r"(?<![\p{L}\p{M}\p{N}\p{Pc}'’])(?:фольг\p{L}*|foil\p{L}*|folie\p{L}*|烫金箔|烫金|箔)",
    uregex.IGNORECASE,
)
_WORD_TAIL = r"[\p{L}\p{M}\p{N}\p{Pc}'’]*"  # hyphens remain word boundaries


def _strip_keys(low, keys):
    """Прибирає з low усі входження ключів (з початку слова, разом із закінченням слова). Повертає (залишок, знайдено?)."""
    hit = False
    for k in sorted(keys, key=len, reverse=True):                 # довші ключі першими: «рожеве золот» раніше за «золот»
        rx = _cached_rx(r"(?<![\p{L}\p{M}\p{N}\p{Pc}'’])" +
                        uregex.escape(k.casefold()) + _WORD_TAIL)
        low, n = rx.subn(' ', low)
        hit = hit or n > 0
    return low, hit


def _residue(low):
    """Значущий залишок (літери / цифри) після прибирання ключів кольору і службових слів."""
    t = _FOIL_WORD.sub(' ', low)
    t = uregex.sub(r"[^\p{L}\p{M}\p{N}\p{Pc}'’]+", ' ', t)
    return re.sub(r'\s+', ' ', t).strip()


def foil_color_norm(color, materials):
    """v3.7.0: нормалізація колонки «Колір фольги» -> (матеріал, розпізнано, підказка).
    Розпізнано — уся клітинка зводиться до ОДНОГО кольору довідника («Срібний», «срібна фольга», «Silver» -> «срібна»).
    Інакше (невідомий колір або зайві слова: «Срібна матова», «Срібний Листок») — окремий матеріал ЦІЛОЮ назвою, як
    для нерозпізнаної назви з v3.3.0; підказка = (схожий колір довідника, зайві слова) для попередження."""
    if color is None:
        return None, False, None
    materials = normalize_foil_materials(materials)
    low = _mat_low(color)
    loose = None
    for mat, keys in materials.items():
        rest, hit = _strip_keys(low, keys)
        if not hit:
            continue
        extra = _residue(rest)
        if not extra:
            return mat, True, None
        if loose is None:
            loose = (mat, extra)
    return low, False, loose


def split_legacy_foil(foil, materials):
    """v3.7.0: стара назва Foil -> (колір як написано, елемент або None) для перетворення файлів у новий формат.
    «Срібний __/__» -> («Срібний», «__/__»); «Фольга зелена» -> («зелена», None); колір не знайдено -> (уся назва без
    слова «фольга», None). Використовується лише засобом перетворення; розрахунок старого формату не змінено."""
    t = text(foil)
    if t is None:
        return None, None
    materials = normalize_foil_materials(materials)
    t = re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', t)).strip()
    low = t.casefold()
    if len(low) != len(t):                       # casefold змінив довжину (ß …) — позиції не збігаються
        low = t.lower()
    spans = []
    for mat, keys in materials.items():
        for k in sorted(keys, key=len, reverse=True):
            for m in uregex.finditer(r"(?<![\p{L}\p{M}\p{N}\p{Pc}'’])" +
                                     uregex.escape(k.casefold()) + _WORD_TAIL, low):
                spans.append((m.start(), m.end()))
        if spans:
            break
    for m in _FOIL_WORD.finditer(low):
        spans.append((m.start(), m.end(), 'w'))
    if not any(len(x) == 2 for x in spans):
        rest = text(re.sub(r'\s+', ' ', _FOIL_WORD.sub(' ', t)).strip())
        return rest, None
    s0, e0 = min((x for x in spans if len(x) == 2), key=lambda x: x[0])
    color = t[s0:e0]
    keep = [True] * len(t)
    for x in spans:
        if len(x) == 2 and (x[0], x[1]) != (s0, e0):
            continue                                 # інші входження кольору лишаються в назві елемента
        for i in range(x[0], x[1]):
            keep[i] = False
    elem = re.sub(r'\s+', ' ', ''.join(ch for ch, k in zip(t, keep) if k)).strip(' ,;-–—')
    return color, (text(elem) if elem else None)


# ---------------- makeready norms ----------------

def read_norms(path):
    """Обладнання | Колірність | ТиражДо | Норма% | Серія | Активно. Для кроку береться МАКСИМАЛЬНА норма серед серій."""
    if not path or not Path(path).exists():
        raise ValueError('Файл норм приладки не знайдено. Виберіть templates/makeready_norms.xlsx або вимкніть норми приладки.')
    wb = load_workbook(path, data_only=True)
    try:
        if 'Norms' not in wb.sheetnames:
            raise ValueError('Файл норм: відсутній лист Norms')
        ws = wb['Norms']
        heads = [text(c.value) for c in ws[1]]
        need = ['Обладнання', 'Колірність', 'ТиражДо', 'Норма%', 'Серія', 'Активно']
        if heads[:6] != need:
            raise ValueError('Файл норм: заголовки мають бути ' + ' | '.join(need))
        table = defaultdict(lambda: defaultdict(list))
        for r in ws.iter_rows(min_row=2, max_col=6, values_only=True):
            if all(blank(v) for v in r):
                continue
            if blank(r[5]) or number(r[5], 'Активно', True, 0) != 1:      # порожньо = неактивний рядок
                continue
            table[number(r[1], 'Колірність', True, 1)][(text(r[0]), text(r[4]) or '1')].append(
                (number(r[2], 'ТиражДо', True, 1), number(r[3], 'Норма%')))
            if table[number(r[1], 'Колірність', True, 1)][(text(r[0]), text(r[4]) or '1')][-1][1] > 100:
                raise ValueError(f'Файл норм: норма приладки {r[3]} % більша за 100 % ({text(r[0])})')
        if not table:
            raise ValueError('Файл норм: немає активних рядків')
        for c in table:
            for k in table[c]:
                table[c][k].sort()
        return {c: dict(v) for c, v in table.items()}
    finally:
        wb.close()


def norm_pct(colors, run, p):
    """(норма %, група колірності, точна_група?)."""
    table = p.get('_Norms')
    if not table or p['UseMakereadyNorms'] != 'Так':
        return 0.0, None, True
    groups = sorted(c for c in table if c >= colors)
    exact = bool(groups)
    g = groups[0] if groups else max(table)
    vals = []
    for steps in table[g].values():
        for upto, n in steps:
            if run <= upto:
                vals.append(n)
                break
        else:
            vals.append(steps[-1][1])
    return max(vals), g, exact


def makeready(colors, run, p):
    n, g, exact = norm_pct(colors, run, p)
    return math.ceil(run * n / 100 - 1e-9), n, g


def bracket_bounds(p):
    table = p.get('_Norms') or {}
    if p.get('UseMakereadyNorms') != 'Так':
        return []
    return sorted({u for c in table.values() for steps in c.values() for u, _ in steps})


# ---------------- input ----------------

def split_sides(value, vd=False):
    """«A + B» -> (лице, зворот, кількість зайвих «+»); ``vd`` keeps legacy input readable."""
    t = text(value)
    if t is None:
        return None, None, 0
    if vd:
        k, sep = attr_key(t), attr_key(VD_SEPARATE)
        if k.startswith(sep):
            rest = t[len(VD_SEPARATE):].strip() if attr_key(t[:len(VD_SEPARATE)]) == sep else ''
            rest = rest[1:].strip() if rest.startswith('+') else rest
            return VD_SEPARATE, (text(rest) if rest else None), 0
    parts_ = [x.strip() for x in t.split('+')]
    face = text(parts_[0])
    back = text(' ; '.join(x for x in parts_[1:] if x)) if len(parts_) > 1 else None
    return face, back, max(0, len(parts_) - 2)


def parse_colors(raw):
    """Фарби однієї сторони -> {ключ: підпис}. «CMYK» = Cyan, Magenta, Yellow, Black."""
    keys = {}
    for t in re.split(r'[;,\n]', str(raw or '')):
        if not t.strip() or blank(t):
            continue
        if color_key(t) == 'cmyk':
            for k, lbl in (('cyan', 'Cyan'), ('magenta', 'Magenta'), ('yellow', 'Yellow'), ('black', 'Black')):
                keys.setdefault(k, lbl)
            continue
        keys.setdefault(color_key(t), color_label(t))
    return keys


def foil_max(v, name):
    """«К-сть елементів тиснення фольгою»: «10+10» -> 20 (кліше, замовлені повторно), «8.2» -> 8 (вниз);
    порожньо або 0 після округлення («0», «0,6») -> None = без обмеження."""
    if blank(v):
        return None
    values = [v] if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool) else str(v).split('+')
    total = Decimal(0)
    for t in values:
        if not t:
            continue
        x = _decimal_value(t, name)
        if x < 0 or not math.isfinite(x):
            raise ValueError(f'{name}: від’ємне або недопустиме значення {v!r}')
        total += x
    n = int(total)
    return n or None                       # 0 = без обмеження (рішення користувача v3.0)


def read_input(path, settings):
    """Деталі з листа Parts (формат PrintParts_*.xlsx). Параметри розрахунку — ЛИШЕ з програми (settings.json)."""
    path = Path(path)
    if path.suffix.lower() not in ('.xlsx', '.xlsm'):
        raise ValueError('Підтримуються лише .xlsx / .xlsm (макроси не виконуються)')
    wf = load_workbook(path, data_only=False)
    wc = load_workbook(path, data_only=True)
    issues, parts = [], []
    locale = str(settings.get('locale') or 'uk')
    try:
        hr = number(settings.get('header_row', 1), 'header_row', True, 1)
        p = resolve_parameters({}, settings)
        for msg, hint in p['_KeyWarns']:
            issues.append(['', '', msg, hint])
        sheet = (settings.get('sheets') or {}).get('parts') or 'Parts'
        if sheet not in wc.sheetnames:
            if len(wc.sheetnames) == 1:
                issues.append(['', '', f'Лист «{sheet}» не знайдено — взято єдиний лист «{wc.sheetnames[0]}»',
                               'Інформаційно; назву листа задає settings.json → sheets → parts'])
                sheet = wc.sheetnames[0]
            else:
                raise ValueError(f'Відсутній лист «{sheet}». Листи файла: {", ".join(wc.sheetnames)}')
        if 'Parameters' in wc.sheetnames:
            issues.append(['', '', 'Лист Parameters у вхідному файлі проігноровано',
                           'З v3.0 параметри розрахунку задаються лише в програмі (вкладка «Параметри»)'])
        ws = wc[sheet]
        p['_Sheet'] = sheet
        fs = wf[ws.title]
        heads = [text(c.value) for c in ws[hr]]
        hkeys = [attr_key(h) if h else None for h in heads]
        nonempty = [h for h in hkeys if h]
        if len(nonempty) != len(set(nonempty)):
            raise ValueError('Заголовки листа деталей повторюються')
        cols = dict(COLUMN_DEFAULTS, **(settings.get('columns') or {}))
        idx = {}
        for k in FIELDS:
            h = cols.get(k) or COLUMN_DEFAULTS[k]
            i = find_column(k, hkeys, cols)
            if i is None:
                if k in OPTIONAL_FIELDS:
                    continue
                raise ValueError(f'Відсутня колонка: {h}')
            idx[k] = i + 1
        if 'FoilElement' in idx and 'FoilColor' not in idx:
            raise ValueError(f'Є колонка «{cols.get("FoilElement") or COLUMN_DEFAULTS["FoilElement"]}», але немає колонки '
                             f'«{cols.get("FoilColor") or COLUMN_DEFAULTS["FoilColor"]}» — колір фольги обов’язковий для елемента')
        names = set()
        comma_rows, plus_rows, ambiguous_color_rows, unknown_mat, zero_max = [], [], [], set(), []
        zero_emb = []                                   # v3.10.0
        legacy_rows, new_rows, loose_mat = [], [], set()
        hdr = lambda k: cols.get(k) or COLUMN_DEFAULTS[k]
        canon, attr_merged = defaultdict(dict), defaultdict(set)
        mats = material_registry(settings)
        spelled = defaultdict(set)

        def canonical(kind, v):          # однакові назви з різним регістром / пробілами / двійниками літер
            if v is None:
                return None
            first = canon[kind].setdefault(attr_key(v), v)
            if first != v:
                attr_merged[kind].add((first, v))
            return first

        for rn in range(hr + 1, ws.max_row + 1):
            vals = {k: ws.cell(rn, c).value for k, c in idx.items()}
            if all(blank(v) for v in vals.values()):
                continue
            if any(ws.cell(rn, c).data_type == 'e' for c in idx.values()):
                raise ValueError(f'Рядок {rn}: клітинка містить помилку Excel')
            name = text(vals.get('PartName'))
            if not name:
                raise ValueError(f'Рядок {rn}: не заповнено назву деталі (PartName)')
            if name in names:
                raise ValueError(f'Назва деталі повторюється: {name} (рядок {rn}). Одна назва — один рядок: '
                                 f'об’єднайте рядки у вхідному файлі')
            names.add(name)
            if fs.cell(rn, idx['RequiredQty']).data_type == 'f' and vals['RequiredQty'] is None:
                raise ValueError(f'Рядок {rn}: формула тиражу без збереженого значення')
            q = number(vals.get('RequiredQty'), f'Рядок {rn} тираж (RequiredQty)', True, 0)
            if q == 0:
                issues.append([rn, name, 'Пропущено: тираж = 0', 'Інформаційно; вкажіть тираж, якщо деталь потрібна'])
                continue
            for k, c in idx.items():
                if k not in ('PartName', 'RequiredQty') and fs.cell(rn, c).data_type == 'f' and vals[k] is None:
                    issues.append([rn, name, f'{FIELD_UA[k]}: формула повернула порожнє значення, прийнято як «немає»',
                                   'Перевірте формулу у вхідному файлі'])
            part: dict[str, Any] = {k: text(vals.get(k)) for k in FIELDS}
            part['PartName'], part['RequiredQty'], part['Row'] = name, q, rn
            raw_c = str(vals.get('Colors') or '')
            if ',' in raw_c:                 # кома замість «;» — окремі фарби, з попередженням
                comma_rows.append(rn)
            # v3.6.7: «/», «і», «and», «&» між фарбами НЕ є роздільником — лише попередження (розбір не змінюється)
            if re.search(r'\s[/&]\s|(?:^|\s)(?:і|and)(?=\s)', raw_c, flags=re.I):
                ambiguous_color_rows.append(rn)
            cf, cb, extra1 = split_sides(raw_c)
            vf, vb, extra2 = split_sides(vals.get('Lacquer_VD'), vd=True)
            vf2, vb2, extra3 = split_sides(vals.get('Lacquer_VD2'))
            uf_, ub, extra4 = split_sides(vals.get('Lacquer_UF'))
            if extra1 or extra2 or extra3 or extra4:
                plus_rows.append(rn)
            face, back = parse_colors(cf), parse_colors(cb)
            for side in (cf, cb):
                for t in re.split(r'[;,\n]', str(side or '')):
                    if t.strip() and not blank(t) and color_key(t) != 'cmyk':
                        spelled[color_key(t)].add(t.strip())
            part['Colors'], part['BackColors'] = tuple(sorted(face)), tuple(sorted(back))
            part['ColorLabels'] = dict(back, **face)
            part['Lacquer_VD'], part['BackVD'] = canonical('Lacquer_VD', vf), canonical('Lacquer_VD', vb)
            part['Lacquer_VD2'], part['BackVD2'] = canonical('Lacquer_VD2', vf2), canonical('Lacquer_VD2', vb2)
            part['Lacquer_UF'], part['BackUF'] = canonical('Lacquer_UF', uf_), canonical('Lacquer_UF', ub)
            part['HasBack'] = bool(part['BackColors'] or part['BackVD'] or part['BackVD2'] or part['BackUF'])
            for k in ('Embossing', 'Debossing'):
                part[k] = canonical(k, part[k])
            fcol, fel, fold = part.get('FoilColor'), part.get('FoilElement'), part.get('Foil')
            if (fcol or fel) and fold:
                raise ValueError(f'Рядок {rn}: заповнено і стару колонку «{hdr("Foil")}» ({fold}), і нові «{hdr("FoilColor")}» / '
                                 f'«{hdr("FoilElement")}» — залиште один спосіб запису фольги')
            if fel and not fcol:
                raise ValueError(f'Рядок {rn}: «{hdr("FoilElement")}» = «{fel}», але «{hdr("FoilColor")}» порожня — '
                                 f'вкажіть колір фольги')
            if fcol:                                   # v3.7.0: новий формат — колір і елемент окремо
                fcol, fel = canonical('FoilColor', fcol), canonical('FoilElement', fel)
                mat, known, loose = foil_color_norm(fcol, mats)
                part['FoilColor'], part['FoilElement'] = fcol, fel
                part['_Mat'], part['_MatKnown'] = mat, known
                part['Foil'] = f'{mat} {fel}' if fel else mat          # елемент-кліше = колір + візерунок
                new_rows.append(rn)
                if not known:
                    (loose_mat.add((fcol, mat) + loose) if loose else unknown_mat.add((fcol, mat)))
            else:
                part['FoilColor'] = part['FoilElement'] = None
                part['Foil'] = canonical('Foil', fold)
                part['_Mat'] = foil_material(part['Foil'], mats)
                part['_MatKnown'] = bool(part['Foil']) and material_known(part['Foil'], mats)      # v3.3.4
                if part['Foil'] and not material_known(part['Foil'], mats):
                    unknown_mat.add((part['Foil'], part['_Mat']))
                if part['Foil']:
                    legacy_rows.append(rn)
            fm = foil_max(vals.get('FoilMax'), f'Рядок {rn} «{COLUMN_DEFAULTS["FoilMax"]}»') if 'FoilMax' in idx else None
            part['FoilMax'] = fm if part['Foil'] else None          # для деталей без фольги колонка ігнорується
            part['_FoilMax'] = part['FoilMax']
            if part['Foil'] and fm is None and not blank(vals.get('FoilMax')):
                zero_max.append((rn, name, vals.get('FoilMax')))
            # v3.10.0: «К-сть кліше конгреву» — той самий формат, діє лише для деталей з конгревом
            em = foil_max(vals.get('EmbossMax'), f'Рядок {rn} «{COLUMN_DEFAULTS["EmbossMax"]}»') if 'EmbossMax' in idx else None
            part['EmbossMax'] = em if part['Embossing'] else None
            part['_EmbMax'] = part['EmbossMax']
            if part['Embossing'] and em is None and not blank(vals.get('EmbossMax')):
                zero_emb.append((rn, name, vals.get('EmbossMax')))
            for k in ('PartTolPlusPct', 'PartTolMinusPct'):     # individual tolerance of the part, %
                part[k] = None if blank(vals.get(k)) else pct(vals.get(k), f'Рядок {rn} {FIELD_UA[k]}')
            if 'Code' in idx:
                cell = ws.cell(rn, idx['Code'])
                if isinstance(cell.value, int) and cell.number_format and set(cell.number_format) == {'0'}:
                    part['Code'] = str(cell.value).zfill(len(cell.number_format))
            parts.append(part)
        if not parts:
            raise ValueError('Немає жодної деталі з тиражем більше нуля')
        if len(parts) > settings.get('limits', {}).get('max_parts', 300):
            raise ValueError('Деталей більше за налаштований ліміт')
        if comma_rows:
            issues.append(['', '', 'Фарби розділено комою — прочитано як окремі фарби (рядки: ' +
                           ', '.join(map(str, comma_rows[:20])) + (' …' if len(comma_rows) > 20 else '') + ')',
                           'Перевірте кількість фарб на листі «Деталі»; стандартний роздільник — «;»'])
        if ambiguous_color_rows:
            issues.append(['', '', 'Можливі роздільники фарб «/», «&», «і» або «and» прочитано як частину назви фарби (рядки: ' +
                           ', '.join(map(str, ambiguous_color_rows[:20])) + (' …' if len(ambiguous_color_rows) > 20 else '') + ')',
                           'Якщо це кілька фарб — розділіть їх «;» у вхідному файлі; перевірте кількість фарб на листі «Деталі»'])
        if plus_rows:
            issues.append(['', '', 'Більше одного «+» у фарбах / лаках (рядки: ' + ', '.join(map(str, plus_rows[:20])) + ')',
                           'До першого «+» — лице, усе після — зворот. Перевірте листи «Деталі»'])
        for rn, name, v in zero_max:
            issues.append([rn, name, f'«{COLUMN_DEFAULTS["FoilMax"]}» = {v} → 0 після округлення вниз — без обмеження',
                           'Інформаційно: 0 або порожньо = кількість позицій деталі на аркуші не обмежується'])
        for rn, name, v in zero_emb:
            issues.append([rn, name, f'«{COLUMN_DEFAULTS["EmbossMax"]}» = {v} → 0 після округлення вниз — без обмеження',
                           'Інформаційно: 0 або порожньо = кількість позицій деталі на аркуші не обмежується'])
        for k, pairs in attr_merged.items():
            issues.append(['', '', f'{FIELD_UA[k]}: однакові назви з різним написанням об’єднано: ' +
                           '; '.join(f'«{b}» = «{a}»' for a, b in sorted(pairs)),
                           'Інформаційно — регістр, зайві пробіли й кириличні/латинські двійники не роблять лак чи фольгу іншими'])
        for foil, m in sorted(unknown_mat):
            issues.append(['', '', f'Фольга «{foil}»: матеріал не розпізнано — прийнято як окремий матеріал «{m}»',
                           'Додайте ключове слово в settings.json → foil_materials або виправте назву (срібна / золота …)'])
        for col, m, like, extra in sorted(loose_mat):          # v3.7.0
            like_label = localized_foil_material_label(like, locale)
            issues.append(['', '', f'«{hdr("FoilColor")}» = «{col}»: схоже на «{like_label}», але є зайві слова «{extra}» — '
                           f'прийнято як окремий матеріал (стрічку) «{m}»',
                           f'Якщо це той самий колір — залиште в колонці лише колір, а візерунок / кліше перенесіть у '
                           f'«{hdr("FoilElement")}»; якщо це інша фольга (фініш, марка) — додайте її в settings.json → foil_materials'])
        if legacy_rows:                                         # v3.7.0
            issues.append(['', '', f'Фольгу записано в старому форматі «{hdr("Foil")}» (колір і елемент однією назвою; рядки: ' +
                           ', '.join(map(str, legacy_rows[:20])) + (' …' if len(legacy_rows) > 20 else '') + ')',
                           f'Інформаційно: розрахунок як у 3.6.7. Рекомендовано колонки «{hdr("FoilColor")}» і «{hdr("FoilElement")}» '
                           f'(перетворення: tools/convert_foil_columns.py)'])
            if new_rows:
                issues.append(['', '', 'У файлі змішано старий і новий формат фольги: однаковий елемент, записаний по-різному '
                               '(«Срібний Листок» і «Срібний» + «Листок»), вважається РІЗНИМИ кліше',
                               'Запишіть усі рядки в одному форматі — краще в новому'])
        merged = {k: v for k, v in spelled.items() if len(v) > 1}
        if merged:
            issues.append(['', '', 'Однакові фарби з різним написанням об’єднано: ' +
                           '; '.join(' = '.join(sorted(v)) for v in merged.values()), 'Інформаційно — дій не потрібно'])
        for i, x in enumerate(parts, 1):
            x['No'] = i
        p['_ShortFoil'] = short_foil_table(parts, p)                   # v3.10.0: без закупівлі + 4 комбінації закупівлі
        p['_HasEmbMax'] = any(x.get('_EmbMax') is not None for x in parts)
        if p['StockEnabled'] == 'Так':
            miss = sorted(p['StockParts'] - {x['PartName'] for x in parts})
            if miss:
                issues.append(['', '; '.join(miss), 'Деталі «на склад» немає у вхідному файлі — проігноровано',
                               'Оновіть перелік у «Параметри → Тираж, допуск, приладка» (кнопка «Оновити перелік з файла»)'])
        if p['BuyFoilCliches'] == 'Так':
            lim_parts = [x for x in parts if x['Foil'] and x['_FoilMax'] is not None and x['_FoilMax'] < p['PartsPerSheet']]
            if lim_parts:
                issues.append(['', ', '.join(f"#{x['No']:02d}" for x in lim_parts),
                               f'«{PARAM_LABELS["BuyFoilCliches"]}» = Так: ліміт «{COLUMN_DEFAULTS["FoilMax"]}» не діє',
                               'Скільки кліше докупити — колонка «Докупити кліше» на листі «Підсумок по деталях»'])
        if buy_emb_cliches(p):
            lim_e = [x for x in parts if x['Embossing'] and x['_EmbMax'] is not None and x['_EmbMax'] < p['PartsPerSheet']]
            if lim_e:
                issues.append(['', ', '.join(f"#{x['No']:02d}" for x in lim_e),
                               f'«{PARAM_LABELS["BuyEmbossCliches"]}» = Так: ліміт «{COLUMN_DEFAULTS["EmbossMax"]}» не діє',
                               'Скільки кліше конгреву докупити — колонка «Докупити кліше конгреву» на листі «Підсумок по деталях»'])
        if fc_mode(p) in FC_CLOSED:
            unit = 'element' if fc_mode(p) == FC_ONE else 'material'
            for e in sorted(p['_ShortFoil'][unit]):
                names_e = ', '.join(x['PartName'] for x in parts
                                    if (x['Foil'] if unit == 'element' else x['_Mat']) == e)
                if buy_cliches(p):
                    how = 'Закупівля кліше = Так: потік заповнюється цим елементом повністю (див. «Докупити кліше»)'
                elif partial_ok(p):
                    how = ('Неповний залишковий аркуш = Так: решта позицій потоку цього елемента — ПОРОЖНІ '
                           '(«○ порожня позиція»), деталі без фольги в цей потік не ставляться')
                else:
                    how = (f'Деталь НЕ РОЗМІЩУЄТЬСЯ: «{PARAM_LABELS["FoilClicheMix"]}» = «{fc_mode(p)}», а кліше замало. '
                           f'Увімкніть «{PARAM_LABELS["BuyFoilCliches"]}» або «{PARAM_LABELS["AllowPartialSheet"]}»')
                issues.append(['', names_e, f'Елемент фольги «{e}» не заповнює цілий потік ({p["ShortSide"]} позиції): '
                               f'«{COLUMN_DEFAULTS["FoilMax"]}» замало', how])
        return parts, p, issues
    finally:
        wf.close()
        wc.close()


# ---------------- compatibility ----------------

def part_tol(part, p):
    """(допуск угору, допуск униз) деталі у частках: індивідуальний з колонок PartTol*, інакше загальний."""
    tp = part.get('PartTolPlusPct')
    tm = part.get('PartTolMinusPct')
    return (p['_tp'] if tp is None else tp / 100), (p['_tm'] if tm is None else tm / 100)


def nominal_bounds(part, p):
    """Межі за допуском без урахування «на склад» (для кандидатних тиражів і відображення)."""
    q = part['RequiredQty']
    tp, tm = part_tol(part, p)
    return max(1, math.ceil(q * (1 - tm) - 1e-9)), math.floor(q * (1 + tp) + 1e-9)


def is_stock(part, p):
    """v3.0.8: деталь «на склад» — угору без обмеження допуску, надлишок не рахується в N."""
    return p.get('StockEnabled') == 'Так' and part['PartName'] in (p.get('StockParts') or ())


def bounds(part, p):
    lo, hi = nominal_bounds(part, p)
    return (lo, STOCK_HI) if is_stock(part, p) else (lo, hi)


def is_deviation(part, pr, p):
    """Тираж ≠ замовленому і рахується в «Допуск діє не більше ніж для N деталей» (надлишок «на склад» — ні)."""
    return pr != part['RequiredQty'] and not (is_stock(part, p) and pr > part['RequiredQty'])


def partial_ok(p):
    return p.get('AllowPartialSheet') == 'Так'


def buy_cliches(p):
    return p.get('BuyFoilCliches') == 'Так'


def buy_emb_cliches(p):
    """v3.10.0: «Закуповувати додаткові кліше конгреву» = Так — ліміт «К-сть кліше конгреву» не діє."""
    return p.get('BuyEmbossCliches') == 'Так'


def deviators_allowed(p):
    """Скільки деталей можуть мати тираж ≠ замовленому (у межах допуску). Решта — точно в кількість."""
    return p.get('TolPartsMax', 0)


def types_limit(p):
    """v3.0.6: «Максимум типів аркушів для однієї деталі». 0 / порожньо = без обмеження."""
    return int(p.get('MaxTypesPerPart') or 0)


def part_type_map(types):
    """Деталь -> список типів аркушів (індекси у types), на яких вона стоїть (позицій > 0)."""
    out = defaultdict(list)
    for i, t in enumerate(types):
        for n, c in t['Counts'].items():
            if c > 0:
                out[n].append(i)
    return out


def types_limit_ok(types, p):
    """Кожна деталь стоїть не більше ніж на MaxTypesPerPart різних типах аркушів (критерій комбінування)."""
    m = types_limit(p)
    return m <= 0 or all(len(v) <= m for v in part_type_map(types).values())


def classify(types, parts, p):
    """Статус кожної деталі: ok (точно в кількість) / soft (у допуску — одна з N дозволених) / hard (порушення).
    hard: поза допуском, 0 шт або у допуску, але деталей з допуском більше за N (найменші відхилення — у межах N)."""
    return _plan_core(types, parts, p)[0]


def emboss_ok(embs, p):
    """Конгрев на аркуші. embs — множина значень Embossing (None = без конгреву)."""
    if p['EmbossMode'] == EMB_SAME:
        return len(embs) <= 1                      # усі однакове кліше або всі без
    if p['EmbossMode'] == EMB_ONE:
        return len(embs - {None}) <= 1             # одне кліше + деталі без конгреву
    return True


def flow_key(x, p):
    """Що має бути однаковим у потоці (стовпці): назва фольги (кліше) — якщо різні елементи заборонені, інакше матеріал."""
    if x['Foil'] is None:
        return None
    return x['Foil'] if fc_mode(p) in FC_BY_ELEMENT else x['_Mat']


def deboss_ok(debs, p):
    """Debossing на аркуші. debs — множина значень Debossing (None = без)."""
    if p['DebossMode'] == DEB_SAME:
        return len(debs) <= 1
    return len(debs - {None}) <= 1                 # один елемент Debossing + деталі без нього


SIDES = (('Colors', 'Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF'),
         ('BackColors', 'BackVD', 'BackVD2', 'BackUF'))


def side_members(group, side):
    """Лице — усі деталі; зворот — лише деталі, що мають зворот."""
    return list(group) if side == 0 else [x for x in group if x.get('HasBack')]


def side_colors(group, side):
    key = SIDES[side][0]
    return set().union(*(set(x.get(key) or ()) for x in side_members(group, side))) if group else set()


def union_colors(group):
    return side_colors(group, 0)


def color_count(group):
    """Колірність аркуша = більша зі сторін (для норм приладки і заголовка схеми)."""
    return max(len(side_colors(group, 0)), len(side_colors(group, 1)))


def side_ok(group, side, p):
    cols, vdk, vd2k, ufk = SIDES[side]
    g = side_members(group, side)
    if not g:
        return True
    vds = {x.get(vdk) for x in g}
    if side == 0 and p.get('VDSeparateMix') == YES and len(vds) > 1:
        vds -= {VD_SEPARATE}  # сумісність старого спеціального значення
    if len(vds) > 1:
        return False
    vd2s = {x.get(vd2k) for x in g}
    if len(vd2s - {None}) > 1:
        return False
    if p.get('VDSeparateMix') == NO and len(vd2s) > 1:
        return False
    uf = {x.get(ufk) for x in g}
    if len(uf - {None}) > 1 or (p['UFNoneMix'] == NO and len(uf) > 1):
        return False
    if len(side_colors(group, side)) > p['MaxColorsPerSheet']:
        return False
    if p['CMYKPantoneMix'] == NO:
        sets = [set(x.get(cols) or ()) for x in g]
        if any(c and c <= CMYK for c in sets) and any(c - CMYK for c in sets):
            return False
    return True


def compatible(group, p):
    if not side_ok(group, 0, p) or not side_ok(group, 1, p):
        return False
    if p.get('BackNoneMix') == NO and len({bool(x.get('HasBack')) for x in group}) > 1:
        return False
    if p['FoilNoneMix'] == NO and len({x['Foil'] is None for x in group}) > 1:
        return False
    if not emboss_ok({x['Embossing'] for x in group}, p):
        return False
    if not deboss_ok({x.get('Debossing') for x in group}, p):
        return False
    if p['FoilMaterialMix'] == NO and len({x['_Mat'] for x in group} - {None}) > 1:
        return False
    if any(x['Foil'] for x in group) and p['FoilFlowLimit'] == 0:
        return False
    return True


def part_cap(x, p):
    """Скільки позицій деталі можна поставити на один тип аркуша: колонка «К-сть елементів тиснення фольгою» і
    (v3.10.0) «К-сть кліше конгреву» — діє менший ліміт. Закупівля кліше знімає лише ліміт свого виду."""
    cap = p['PartsPerSheet']
    if not buy_cliches(p) and x.get('_FoilMax') is not None:      # v3.0.8: кліше фольги докуповуються — ліміт не діє
        cap = min(cap, x['_FoilMax'])
    if not buy_emb_cliches(p) and x.get('_EmbMax') is not None:   # v3.10.0: ліміт кліше конгреву
        cap = min(cap, x['_EmbMax'])
    return cap


SWITCH_LABEL = {'CMYKPantoneMix': 'Мікс CMYK і Pantone', 'UFNoneMix': 'Мікс УФ-лаку з деталями без УФ',
                'BackNoneMix': 'Деталі з лицем і зворотом разом із деталями без звороту',
                'VDSeparateMix': 'Мікс деталей із ВД-лаком 2-го прогону та без нього',
                'DebossMode': 'Debossing на аркуші',
                'FoilNoneMix': 'Мікс деталей з тисненням фольгою і деталей без тиснення фольгою на аркуші', 'EmbossMode': 'Конгрев на аркуші',
                'FoilClicheMix': 'Елементи фольги в одному потоці',
                'FoilMaterialMix': 'Різні матеріали фольги'}


def incompat_reasons(a, b, p):
    """Чому дві деталі не можуть стояти на одному аркуші: [(код, текст)]. Код = ключ перемикача або 'colors'/'vd'/'uf2'."""
    out = []
    for side, tag in ((0, ''), (1, 'зворот: ')):
        cols, vdk, vd2k, ufk = SIDES[side]
        g = side_members([a, b], side)
        if len(g) < 2:
            continue
        vds = {g[0].get(vdk), g[1].get(vdk)}
        if len(vds) > 1:
            if side == 0 and VD_SEPARATE in vds and p.get('VDSeparateMix') == NO:
                out.append(('VDSeparateMix', 'старий формат окремого прогону зі звичайним лаком ВД'))
            else:
                out.append(('vd', tag + 'різні лаки ВД'))
        vd2s = {g[0].get(vd2k), g[1].get(vd2k)}
        if len(vd2s - {None}) > 1:
            out.append(('vd2', tag + 'різні лаки ВД 2-го прогону'))
        elif p.get('VDSeparateMix') == NO and len(vd2s) > 1:
            out.append(('VDSeparateMix', tag + 'ВД-лак 2-го прогону і без 2-го прогону'))
        uf = {g[0].get(ufk), g[1].get(ufk)}
        if len(uf - {None}) > 1:
            out.append(('uf2', tag + 'різні УФ-лаки'))
        elif p['UFNoneMix'] == NO and len(uf) > 1:
            out.append(('UFNoneMix', tag + 'УФ і без УФ'))
        nc = len(set(g[0].get(cols) or ()) | set(g[1].get(cols) or ()))
        if nc > p['MaxColorsPerSheet']:
            out.append(('colors', f'{tag}разом {nc} фарб > {p["MaxColorsPerSheet"]}'))
        if p['CMYKPantoneMix'] == NO:
            sa, sb = set(g[0].get(cols) or ()), set(g[1].get(cols) or ())
            if (sa and sa <= CMYK and sb - CMYK) or (sb and sb <= CMYK and sa - CMYK):
                out.append(('CMYKPantoneMix', tag + 'CMYK і Pantone'))
    if p.get('BackNoneMix') == NO and bool(a.get('HasBack')) != bool(b.get('HasBack')):
        out.append(('BackNoneMix', 'зі зворотом і без звороту'))
    if not deboss_ok({a.get('Debossing'), b.get('Debossing')}, p):
        out.append(('DebossMode', 'різні Debossing' if a.get('Debossing') and b.get('Debossing') else 'Debossing і без'))
    if p['FoilNoneMix'] == NO and (a['Foil'] is None) != (b['Foil'] is None):
        out.append(('FoilNoneMix', 'фольга і без фольги'))
    if not emboss_ok({a['Embossing'], b['Embossing']}, p):
        out.append(('EmbossMode', 'різні кліше конгреву' if a['Embossing'] and b['Embossing'] else 'конгрев і без конгреву'))
    if p['FoilMaterialMix'] == NO and a['_Mat'] and b['_Mat'] and a['_Mat'] != b['_Mat']:
        out.append(('FoilMaterialMix', 'різні матеріали фольги'))
    return out


def compat_matrix(parts, p):
    n = len(parts)
    return frozenset((i, j) for i in range(n) for j in range(i + 1, n) if compatible([parts[i], parts[j]], p))


def short_foil_elements(parts, p):
    """v3.0.7: елементи фольги, які НІКОЛИ не заповнять цілий потік: сума «К-сть елементів тиснення фольгою»
    усіх деталей з цим елементом < «Деталей у потоці». Для них (лише коли різні елементи в потоці заборонені)
    потік доповнюється деталями БЕЗ фольги — інакше така деталь не розміщується взагалі (V33).
    Інший елемент фольги в такому потоці заборонений завжди."""
    S = p['ShortSide']
    out = {}
    for unit, key in (('element', 'Foil'), ('material', '_Mat')):     # v3.1.0: елемент (кліше) і матеріал (стрічка)
        cap = defaultdict(int)
        for x in parts:
            if x.get('Foil'):
                cap[x[key]] += part_cap(x, p)
        out[unit] = frozenset(e for e, c in cap.items() if c < S)
    return out


def short_foil_table(parts, p):
    """v3.10.0: «короткі» елементи без закупівлі кліше фольги (як у 3.9.8, ключі element / material) + ті самі набори
    для 4 комбінацій закупівлі (фольга × конгрев) у ключі 'by_buy' — ліміт кліше конгреву теж зменшує ємність елемента.
    Набори для перемикачів у «Варіантах розрахунку» беруться з таблиці, а не з застарілого p['_ShortFoil']."""
    out = dict(short_foil_elements(parts, with_overrides(p, {'BuyFoilCliches': 'Ні'})))
    out['by_buy'] = {(bf, be): short_foil_elements(parts, with_overrides(p, {'BuyFoilCliches': bf, 'BuyEmbossCliches': be}))
                     for bf in ('Ні', 'Так') for be in ('Ні', 'Так')}
    return out


def _short_now(p):
    """«Короткі» одиниці для поточних перемикачів закупівлі або None (таблиці немає — старий формат / тести)."""
    sf = p.get('_ShortFoil')
    if not isinstance(sf, dict) or 'by_buy' not in sf:
        return None
    return sf['by_buy'].get((p.get('BuyFoilCliches', 'Ні'), p.get('BuyEmbossCliches', 'Ні')))


def _unit_set(sf, p):
    if fc_mode(p) == FC_ONE:
        return sf.get('element', frozenset())
    if fc_mode(p) == FC_MIXED:
        return sf.get('material', frozenset())
    return frozenset()


def short_set(p):
    """«Короткі» одиниці стовпця для поточного режиму (елементи — FC_ONE, матеріали — FC_MIXED)."""
    sf = p.get('_ShortFoil') or {}
    if not isinstance(sf, dict):                    # старий формат (множина елементів)
        sf = {'element': frozenset(sf), 'material': frozenset()}
    if 'by_buy' in sf:                              # v3.10.0: без закупівлі кліше фольги, конгрев — за поточним перемикачем
        sf = sf['by_buy'].get(('Ні', p.get('BuyEmbossCliches', 'Ні')), sf)
    if fc_mode(p) == FC_ONE:
        return sf.get('element', frozenset())
    if fc_mode(p) == FC_MIXED:
        return sf.get('material', frozenset())
    return frozenset()


def short_foil(p):
    """v3.0.9: виняток v3.0.7 («короткий» елемент + деталі без фольги в одному потоці) ПРИБРАНО — він порушував
    «Різні елементи фольги в одному потоці» = Заборонено. Потік з фольгою = лише один елемент (+ порожні позиції,
    якщо дозволено неповний аркуш). Функція лишається для сумісності і завжди повертає порожню множину."""
    return frozenset()


def short_unplaceable(x, p):
    """Деталь з елементом, кліше якого не заповнюють потік, коли немає ні закупівлі кліше, ні неповного аркуша."""
    if not (fc_mode(p) in FC_CLOSED and bool(x.get('Foil'))) or partial_ok(p):
        return False
    now = _short_now(p)
    if now is not None:                             # v3.10.0: з урахуванням обох закупівель (фольга, конгрев)
        return flow_key(x, p) in _unit_set(now, p)
    return flow_key(x, p) in short_set(p) and not buy_cliches(p)


def layout(counts, group, p):
    """Fixed positions. Flow = line of ShortSide places along the feed; one foil material (or none) per flow.
    FoilClicheMix = Заборонено: in a foil flow every place has the SAME foil element (name) — no other foil, no plain part."""
    F, S = p['LongSide'], p['ShortSide']
    strict = fc_mode(p) in FC_CLOSED             # v3.1.0: стовпець з фольгою лише з фольги (+ порожні)
    by = {x['PartName']: x for x in group}
    foil_items = defaultdict(list)
    none_items = []
    for name in sorted(counts, key=lambda n: by[n]['No']):
        m = flow_key(by[name], p)
        (none_items if m is None else foil_items[m]).extend([name] * counts[name])
    flows = [[] for _ in range(F)]
    allow_empty = partial_ok(p)
    k = 0
    for m in sorted(foil_items):
        items = foil_items[m]
        closed = strict and m not in short_foil(p)       # потік лише цього елемента (+ порожні позиції, v3.0.8)
        if closed and len(items) % S and not allow_empty:
            return None
        for j in range(math.ceil(len(items) / S)):
            if k >= p['FoilFlowLimit']:
                return None
            flows[k] = items[j * S:(j + 1) * S]
            if closed:
                flows[k] += [EMPTY] * (S - len(flows[k]))
            k += 1
    for i in range(F):
        while len(flows[i]) < S:
            if none_items:
                flows[i].append(none_items.pop(0))
            elif allow_empty:
                flows[i].append(EMPTY)
            else:
                return None
    if none_items:
        return None
    st = {'Flows': flows, 'Counts': dict(Counter(n for fl in flows for n in fl if n != EMPTY))}
    derive(st, by, p)
    return st if validate_type(st, by, p) else None


def derive(st, by, p):
    st['FlowMat'] = []
    st['Empty'] = sum(n == EMPTY for fl in st['Flows'] for n in fl)
    for fl in st['Flows']:
        mats = {by[n]['_Mat'] for n in fl if n != EMPTY} - {None}
        st['FlowMat'].append(next(iter(mats)) if len(mats) == 1 else ('КОНФЛІКТ' if mats else None))
    has_foil = any(st['FlowMat'])
    has_emb = any(by[n]['Embossing'] for n in st['Counts'])
    trig = p['OrientationTrigger']
    st['Rotated'] = has_foil if trig == 'foil' else has_emb if trig == 'emboss' else (has_foil or has_emb)
    st['ColorCount'] = color_count([by[n] for n in st['Counts']])


def validate_type(st, by, p):
    F, S = p['LongSide'], p['ShortSide']
    if len(st['Flows']) != F or any(len(fl) != S for fl in st['Flows']):
        return False
    if not st['Counts'] or not compatible([by[n] for n in st['Counts']], p):
        return False
    if st.get('Empty') and not partial_ok(p):
        return False
    if 'КОНФЛІКТ' in st['FlowMat']:
        return False
    if sum(m is not None for m in st['FlowMat']) > p['FoilFlowLimit']:
        return False
    mode = fc_mode(p)
    if mode != FC_ANY:
        for fl in st['Flows']:
            foils = {by[n]['Foil'] for n in fl if n != EMPTY}
            if mode == FC_ONE and len(foils) > 1 and foils - {None}:   # інший елемент або деталь без фольги
                return False
            if mode == FC_PLAIN and len(foils - {None}) > 1:           # лише різні елементи фольги заборонені
                return False
            if mode == FC_MIXED and None in foils and foils - {None}:  # фольга + деталь без фольги заборонені
                return False
    if any(c > part_cap(by[n], p) for n, c in st['Counts'].items()):   # «К-сть елементів тиснення фольгою»
        return False
    return True


def outside(pr, lo, hi):
    return lo - pr if pr < lo else (pr - hi if pr > hi else 0)


def evaluate(counts, n, group, p, colors, bnd=None):
    """(порушень, величина порушень, деталей не точно в кількість, видати аркушів, відхилення²).
    bnd — v3.6.0: межі деталей, пораховані заздалегідь (build_type), {назва: (lo, hi)}."""
    viol = mag = ndev = 0
    pen = 0.0
    for x in group:
        lo, hi = bnd[x['PartName']] if bnd else bounds(x, p)
        pr = counts[x['PartName']] * n
        d = outside(pr, lo, hi)
        viol += d > 0
        mag += d
        ndev += is_deviation(x, pr, p)
        pen += abs(pr - x['RequiredQty']) ** INTERNAL['PenaltyPower']
    return viol, mag, ndev, n + makeready(colors, n, p)[0], pen


def fill_counts(group, n, p, round_foil, partial=False, lo=None, cap=None):
    """partial=True (v3.0.8, «Неповний залишковий аркуш»): позиції, які нічим заповнити, лишаються порожніми.
    lo / cap — v3.6.0: нижні межі і ліміти позицій, пораховані один раз на групу (build_type), а не на кожен тираж."""
    P, S = p['PartsPerSheet'], p['ShortSide']
    cap = cap if cap is not None else {x['PartName']: part_cap(x, p) for x in group}   # лише читається
    c = {x['PartName']: max(1, math.ceil((lo[x['PartName']] if lo is not None else bounds(x, p)[0]) / n)) for x in group}
    if sum(c.values()) > P or any(c[k] > cap[k] for k in c):
        return None
    if round_foil:
        tot = defaultdict(int)
        for x in group:
            if flow_key(x, p):
                tot[flow_key(x, p)] += c[x['PartName']]
        for m, t in tot.items():
            if m in short_foil(p):                         # «короткий» елемент — потік доповнять деталі без фольги
                continue
            members = [x for x in group if flow_key(x, p) == m]
            for _ in range((-t) % S):
                free = [x for x in members if c[x['PartName']] < cap[x['PartName']]]
                if not free:
                    return None
                y = min(free, key=lambda x: (c[x['PartName']] * n / x['RequiredQty'], x['PartName']))
                c[y['PartName']] += 1
        if sum(c.values()) > P:
            return None
    plain = [x for x in group if x['_Mat'] is None]
    if round_foil and not plain:
        while sum(c.values()) < P:
            if P - sum(c.values()) < S:
                return None
            best = None
            for m in {flow_key(x, p) for x in group}:
                members = [x for x in group if flow_key(x, p) == m]
                trial = dict(c)
                for _ in range(S):
                    free = [x for x in members if trial[x['PartName']] < cap[x['PartName']]]
                    if not free:
                        trial = None
                        break
                    y = min(free, key=lambda x: (trial[x['PartName']] * n / x['RequiredQty'], x['PartName']))
                    trial[y['PartName']] += 1
                if trial is None:
                    continue
                worst = max(trial[x['PartName']] * n / x['RequiredQty'] for x in members)
                if best is None or worst < best[0]:
                    best = (worst, trial)
            if best is None:
                return None
            c = best[1]
        return c
    # v3.6.0: купа замість min() по всіх деталях на кожну позицію. Ключ той самий (назва деталі унікальна — нічиїх
    # немає), змінюється лише ключ щойно доданої деталі, тому вибір на кожному кроці збігається з попереднім кодом.
    req = {x['PartName']: x['RequiredQty'] for x in group}
    heap = [(c[k] * n / req[k], -req[k], k) for k in req if c[k] < cap[k]]
    heapq.heapify(heap)
    total = sum(c.values())
    while total < P:
        if not heap:
            return c if partial else None
        k = heapq.heappop(heap)[2]
        c[k] += 1
        total += 1
        if c[k] < cap[k]:
            heapq.heappush(heap, (c[k] * n / req[k], -req[k], k))
    return c


_CACHE = {}


def build_type(group, p):
    """Best composition for a group; run length tried both ways (max / min need) under the hood."""
    # v3.6.0: у кеші зберігається і сам p — поки запис живий, p не знищується, тому id(p) не може дістатися іншому
    # набору параметрів (раніше після збирання сміття новий dict міг отримати той самий id і чужий результат)
    key = (tuple(sorted(x['PartName'] for x in group)), id(p))
    hit = _CACHE.get(key)
    if hit is not None and hit[0] is p:
        return hit[1]
    best = best_key = None
    P = p['PartsPerSheet']
    if compatible(group, p) and len(group) <= P:
        colors = color_count(group)
        floor_n = max(1, p['MinSheetsPerType'])
        brk = bracket_bounds(p)
        bnd = {x['PartName']: bounds(x, p) for x in group}          # v3.6.0: один раз на групу
        lo_m = {k: v[0] for k, v in bnd.items()}
        cap_m = {x['PartName']: part_cap(x, p) for x in group}
        cands = {floor_n}
        for x in group:
            lo = lo_m[x['PartName']]
            for q in {lo, x['RequiredQty']}:
                for k in range(1, P + 1):
                    cands.add(max(floor_n, math.ceil(q / k)))
        # v3.0.9: евристика будує неповний аркуш ЛИШЕ для залишку «короткого» елемента фольги (кліше не заповнюють потік)
        modes = [False, True] if (partial_ok(p) and len(group) == 1 and fc_mode(p) in FC_CLOSED
                                  and group[0].get('Foil') and flow_key(group[0], p) in short_set(p)) else [False]
        seen = set()                                # v3.6.0: однаковий склад c уже оцінено — повтор нічого не змінить
        for partial in modes:                       # неповний аркуш — лише якщо повного немає (v3.0.8)
            if best is not None:
                break
            for n0 in sorted(cands):
                for rf in ((False,) if partial else (False, True)):
                    c = fill_counts(group, n0, p, rf, partial, lo_m, cap_m)
                    if c is None:
                        continue
                    sig = (partial, tuple(sorted(c.items())))
                    if sig in seen:                 # ті самі layout, runs, keep і trial → ті самі ключі; best
                        continue                    # оновлюється лише на строго менший ключ, тож результат той самий
                    seen.add(sig)
                    st = layout(c, group, p)
                    if st is None:
                        continue
                    runs = [math.ceil(x['RequiredQty'] / c[x['PartName']]) for x in group]
                    keep = max(math.ceil(lo_m[x['PartName']] / c[x['PartName']]) for x in group)
                    trial = {max(floor_n, max(runs)), max(floor_n, min(runs), keep)}
                    trial |= {b + 1 for n in list(trial) for b in brk if n <= b < n * 1.25}
                    for nn in sorted(trial):
                        k = evaluate(c, nn, group, p, colors, bnd) + (-nn,)
                        if best_key is None or k < best_key:
                            best = dict(st, NumSheets=nn)
                            best_key = k
    res = (best, best_key[0] if best_key else None)
    _CACHE[key] = (p, res)
    return res


def printed(types):
    out = Counter()
    for st in types:
        for n, c in st['Counts'].items():
            out[n] += c * st['NumSheets']
    return out


def issued_total(types, p):
    return sum(t['NumSheets'] + makeready(t['ColorCount'], t['NumSheets'], p)[0] for t in types)


def _plan_core(types, parts, p):
    """v3.6.0: один прохід замість classify() + plan_score() (раніше classify рахувався 2–3 рази на одне порівняння
    планів, printed — 3 рази). Повертає (статуси деталей, оцінка plan_score). Результат ідентичний попередньому:
    ті самі формули, той самий порядок підсумовування."""
    q = printed(types)
    res, soft = {}, []
    oob = oob_mag = 0
    pen = 0.0
    power = INTERNAL['PenaltyPower']
    for x in parts:
        name, req = x['PartName'], x['RequiredQty']
        lo, hi = bounds(x, p)
        pr = q[name]
        if pr == req:
            res[name] = 'ok'
        elif is_stock(x, p) and pr > req:
            res[name] = 'stock'                         # на склад: без ліміту вгору, не входить у N
        elif pr > 0 and lo <= pr <= hi:
            soft.append((abs(pr - req) / req, x['No'], name, abs(pr - req)))
        else:
            res[name] = 'hard'
        if pr == 0 or not lo <= pr <= hi:
            oob += 1
            oob_mag += outside(pr, lo, hi) or 1
        pen += abs(pr - req) ** power
    soft.sort()
    n_allow = deviators_allowed(p)
    exc = exc_mag = 0
    for i, (_, _, name, d) in enumerate(soft):
        if i < n_allow:
            res[name] = 'soft'
        else:
            res[name] = 'hard'
            exc += 1
            exc_mag += d
    return res, (oob, oob_mag, exc, exc_mag, issued_total(types, p), pen)


def plan_score(types, parts, p):
    """(поза допуском / 0 шт, їх величина, «зайвих» деталей з допуском понад N, їх величина, видати аркушів, відхилення²).
    Порівнюється по черзі: недодрук / надтираж поза допуском завжди гірший за перевищення N."""
    return _plan_core(types, parts, p)[1]


def dedup(types, p):
    merged = {}
    for st in types:
        key = (p['LongSide'], p['ShortSide'], tuple(tuple(fl) for fl in st['Flows']), st['Rotated'])
        if key in merged:
            merged[key]['NumSheets'] += st['NumSheets']
        else:
            merged[key] = dict(st)
    return list(merged.values())


def repack_after_dedup(types, parts, p):
    """Fixed compositions. A type is removed only if no part drops to 0 and neither the number
    nor the SIZE of tolerance violations grows; then NumSheets are tuned."""
    before = len(types)
    floor_n = max(1, p['MinSheetsPerType'])
    def key(ts):                                  # v3.3.0: + кількість деталей з допуском (критерій 4)
        cl_, sc_ = _plan_core(ts, parts, p)       # v3.6.0: один прохід
        return sc_[:4] + (sum(v == 'soft' for v in cl_.values()),) + sc_[4:]
    best = key(types)
    names = [x['PartName'] for x in parts]
    for i in sorted(range(len(types)), key=lambda i: types[i]['NumSheets']):
        saved = types[i]['NumSheets']
        types[i]['NumSheets'] = 0
        active = [t for t in types if t['NumSheets']]
        q = printed(active)
        sc = key(active)
        if all(q[n] > 0 for n in names) and sc[:4] <= best[:4]:
            best = sc
        else:
            types[i]['NumSheets'] = saved
    types = [t for t in types if t['NumSheets'] > 0]
    for _ in range(3):
        changed = False
        for st in types:
            for step in (-1, 1):
                while True:
                    nn = st['NumSheets'] + step
                    if nn < floor_n:
                        break
                    old = st['NumSheets']
                    st['NumSheets'] = nn
                    sc = key(types)
                    if sc < best:
                        best, changed = sc, True
                    else:
                        st['NumSheets'] = old
                        break
        if not changed:
            break
    return types, (f'Типів до/після: {before} → {len(types)}; поза допуском: {best[0]}; понад N з допуском: {best[2]}; '
                   f'чистих аркушів: {sum(t["NumSheets"] for t in types)}')


def _group(parts, p, order_key):
    problems, groups, pending = [], [], []
    for x in sorted(parts, key=order_key):
        for g in groups:
            st, v = build_type(g + [x], p)
            if st is not None and v == 0:
                g.append(x)
                break
        else:
            st, v = build_type([x], p)
            if st is None:
                pending.append(x)            # сама не заповнює аркуш (ліміт позицій фольги) — шукає партнерів нижче
                continue
            groups.append([x])
    changed = True
    while changed:
        changed = False
        for i in range(len(groups)):
            for j in range(i + 1, len(groups)):
                st, v = build_type(groups[i] + groups[j], p)
                if st is not None and v == 0:
                    groups[i] = groups[i] + groups.pop(j)
                    changed = True
                    break
            if changed:
                break
    changed = True
    while changed:
        changed = False
        for i in sorted(range(len(groups)), key=lambda i: len(groups[i])):
            others = [list(g) for j, g in enumerate(groups) if j != i]
            ok = True
            for x in sorted(groups[i], key=lambda x: -x['RequiredQty']):
                for g in others:
                    st, v = build_type(g + [x], p)
                    if st is not None and v == 0:
                        g.append(x)
                        break
                else:
                    ok = False
                    break
            if ok:
                groups = others
                changed = True
                break
    while pending:
        x = pending.pop(0)
        best = None
        for g in groups:                      # спершу до наявної групи (без порушень, потім будь-яка розкладка)
            st, v = build_type(g + [x], p)
            if st is not None and (best is None or v < best[0]):
                best = (v, g)
        if best is not None:
            best[1].append(x)
            continue
        g = [x]                               # інакше — нова група з іншими «очікуючими» деталями
        for y in list(pending):
            if compatible(g + [y], p):
                g.append(y)
                if build_type(g, p)[0] is not None:
                    break
        if build_type(g, p)[0] is not None:
            for y in g[1:]:
                pending.remove(y)
            groups.append(g)
        else:
            problems.append(['', x['PartName'], 'Деталь неможливо розмістити на жодному аркуші', unplaceable_reason(x, p)])
    return groups, problems


ORDERS = [lambda x: (x['Foil'] is not None, -x['RequiredQty'], x['PartName']),
          lambda x: (x['_Mat'] or '', x['Embossing'] or '', -x['RequiredQty'], x['PartName']),
          lambda x: (x['RequiredQty'], x['PartName']),
          lambda x: (x['No'],)]


def solve_heuristic(parts, p, progress=None):
    """Returns types, baseline, repack status, problems, final groups, pool of candidate groups."""
    _CACHE.clear()
    best, pool = None, []
    rare = Counter(x['_Mat'] for x in parts if x['_Mat'])
    orders = ORDERS + [lambda x: (rare[x['_Mat']] if x['_Mat'] else 10 ** 6, x['RequiredQty'], x['PartName'])]
    for k, order in enumerate(orders):
        groups, problems = _group(parts, p, order)
        pool += groups
        types = [build_type(g, p)[0] for g in groups]
        sc = (len(problems), len(groups), plan_score(types, [x for g in groups for x in g], p)[1:])
        if best is None or sc < best[0]:
            best = (sc, groups, problems)
        if progress:
            progress(5 + int(15 * (k + 1) / len(orders)), f'Евристичний пошук: варіант {k + 1}/{len(orders)}')
    _, groups, problems = best
    placed = [x for g in groups for x in g]
    types = [build_type(g, p)[0] for g in groups]
    baseline = len(types)
    types, status = repack_after_dedup(dedup([dict(t) for t in types], p), placed, p)
    by = {x['PartName']: x for x in parts}
    for t in types:
        if not validate_type(t, by, p):
            raise ValueError('Внутрішня перевірка типу аркуша не пройдена')
    if not types_limit_ok(types, p):          # евристика: групи не перетинаються — кожна деталь рівно на одному типі
        raise ValueError('Внутрішня перевірка: деталь на більшій кількості типів аркушів, ніж дозволено')
    return types, baseline, status, problems, groups, pool


def solve(parts, p, progress=None):
    """Heuristic only (used by tests)."""
    t, b, s, pr, _, _ = solve_heuristic(parts, p, progress)
    return t, b, s, pr


def type_lower_bound(parts, p):
    """Guaranteed lower bound on the number of sheet types: the largest set of pairwise incompatible parts."""
    n = len(parts)
    adj = [set() for _ in range(n)]
    for i in range(n):
        for j in range(i + 1, n):
            if not compatible([parts[i], parts[j]], p):
                adj[i].add(j)
                adj[j].add(i)
    best = [0]

    def bk(r, cand, excl):
        if not cand and not excl:
            best[0] = max(best[0], len(r))
            return
        if len(r) + len(cand) <= best[0]:
            return
        piv = max(cand | excl, key=lambda u: len(adj[u] & cand))
        for v in list(cand - adj[piv]):
            bk(r | {v}, cand & adj[v], excl & adj[v])
            cand = cand - {v}
            excl = excl | {v}
    bk(set(), set(range(n)), set())
    return max(best[0], math.ceil(n / p['PartsPerSheet']), 1 if n else 0)


# ---------------- diagnostics ----------------

def placeable(x, p):
    """Чи може деталь у принципі стояти на аркуші (фарби, потоки фольги) — для точної моделі (v3.0.7)."""
    if len(x.get('Colors') or ()) > p['MaxColorsPerSheet'] or len(x.get('BackColors') or ()) > p['MaxColorsPerSheet']:
        return False
    if short_unplaceable(x, p):                       # v3.0.9: не заповнить потік — у точну модель не йде
        return False
    return not (x.get('Foil') and p['FoilFlowLimit'] == 0)


def unplaceable_reason(x, p):
    for key, side in (('Colors', 'лице'), ('BackColors', 'зворот')):
        if len(x.get(key) or ()) > p['MaxColorsPerSheet']:
            return (f"Деталь має {len(x[key])} фарб ({side}) > максимуму {p['MaxColorsPerSheet']} на аркуші "
                    f"(машина — до {ABS_MAX_COLORS} фарб) — зменшіть кількість фарб деталі")
    if short_unplaceable(x, p):
        return (f"Елемент фольги «{foil_element_label(x)}»: кліше {x.get('_FoilMax')} < {p['ShortSide']} позицій потоку, а "
                f"«{PARAM_LABELS['FoilClicheMix']}» = «{fc_mode(p)}». Увімкніть "
                f"«{PARAM_LABELS['BuyFoilCliches']}» = Так або «{PARAM_LABELS['AllowPartialSheet']}» = Так, "
                f"або дозвольте різні елементи в потоці")
    if x['Foil'] and p['FoilFlowLimit'] == 0:
        return 'Фольга не може тиснутись: потоків з фольгою 0 — перевірте константу машини MaxFoilFlows'
    if x['Foil'] and p['LongSide'] > p['FoilFlowLimit']:
        free = (p['LongSide'] - p['FoilFlowLimit']) * p['ShortSide']
        return (f"Аркуш має {plural_count('uk', 'flow', p['LongSide'])}, а фольгою тиснуться лише "
                f"{p['FoilFlowLimit']} (вставок машини {p['MaxFoilFlows']}): решту {free} позицій мають зайняти деталі без фольги, "
                f'сумісні з цією (лаки, Debossing, конгрев, фарби), а таких немає — зменшіть «Потоків на аркуші» або дозвольте мікси')
    if x.get('Embossing') and x.get('_EmbMax') is not None and not buy_emb_cliches(p) \
            and part_cap(x, p) < p['PartsPerSheet'] and part_cap(x, p) == x['_EmbMax']:      # v3.10.0
        return (f'Деталь може займати не більше {part_cap(x, p)} позицій на аркуші («{COLUMN_DEFAULTS["EmbossMax"]}»), '
                f'а сумісних деталей, щоб заповнити решту {p["PartsPerSheet"] - part_cap(x, p)} позицій, немає — '
                f'увімкніть «{PARAM_LABELS["BuyEmbossCliches"]}», змініть «{PARAM_LABELS["EmbossMode"]}» '
                f'або збільште значення в колонці')
    if x['Foil'] and part_cap(x, p) < p['PartsPerSheet']:
        return (f'Деталь може займати не більше {part_cap(x, p)} позицій на аркуші («{COLUMN_DEFAULTS["FoilMax"]}»), '
                f'а сумісних деталей, щоб заповнити решту {p["PartsPerSheet"] - part_cap(x, p)} позицій, немає — '
                f'дозвольте мікси (лаки, Debossing, фольга) або збільште значення в колонці')
    return 'Не вдалося підібрати розкладку — перевірте фарби, лаки та фольгу деталі'


def violation_reason(x, pr, lo, hi, p, types):
    m = max(1, p['MinSheetsPerType'])
    if lo <= pr <= hi and pr > 0:
        return (f'Тираж у межах допуску, але деталей з тиражем ≠ замовленому більше, ніж дозволено '
                f'({PARAM_LABELS["TolPartsMax"]} = {deviators_allowed(p)}) — збільшіть N або дозвольте мікси')
    if pr > hi:
        if m > hi:
            return (f'Мінімум типу {m} аркушів дає щонайменше {m} шт > межі {hi} — '
                    f'зменшіть мінімум аркушів одного типу або збільшіть допуск угору')
        runs = [t['NumSheets'] for t in types if x['PartName'] in t['Counts']]
        return (f'Деталь займає щонайменше 1 позицію на аркуші з тиражем {min(runs) if runs else "?"} — '
                f'збільшіть допуск угору або дозвольте мікси, щоб деталь потрапила на аркуш з меншим тиражем'
                + _limit_hint(x, p, types))
    return (f'Надруковано {pr} < межі {lo} — збільшіть допуск униз, дозвольте мікси або зменшіть мінімум аркушів одного типу'
            + _limit_hint(x, p, types))


def _limit_hint(x, p, types):
    m = types_limit(p)
    n = sum(1 for t in types if t['Counts'].get(x['PartName']))
    if m > 0 and n >= m:
        return (f'; деталь уже на {n} з {m} дозволених типів аркушів («{PARAM_LABELS["MaxTypesPerPart"]}») — '
                f'збільшіть це значення або поставте 0 (без обмеження)')
    return ''


# ---------------- rules & output ----------------

def rule_desc(desc, p, locale='uk'):
    """Тексти правил з фактичною геометрією запуску (будь-яка кількість потоків і деталей у потоці)."""
    L, S = p['LongSide'], p['ShortSide']
    vals = dict(L=L, S=S, P=L * S, FF=p.get('FoilFlowLimit', L), MF=p.get('MaxFoilFlows', 8),
                POS=plural_count(locale, 'position', L * S),
                SPOS=plural_count(locale, 'position', S),
                PLAIN=grid_text(S, L, locale), FOILG=grid_text(L, S, locale))
    for k, v in vals.items():
        desc = desc.replace('{' + k + '}', str(v))
    return desc


def rules(p, settings, locale='uk'):
    res = []
    configured = settings.get('columns') or {}
    translated_columns = localized_columns(locale)
    for name, (fields, keys, desc) in SPECS.items():
        rid = rule_id(name)
        cols = {}
        for key, default in COLUMN_DEFAULTS.items():
            custom = configured.get(key)
            cols[key] = custom if custom and custom != default else translated_columns.get(key, default)
        localized_desc = localized_rule_description(rid, locale, fallback=desc)
        res.append({'rule_id': rid, 'rule_name': name,
                    'rule_label': localized_rule_label(rid, locale, fallback=name),
                    'sheet': (settings.get('sheets') or {}).get('parts') or 'Parts',
                    'source_columns': [cols.get(k, k) for k in fields],
                    'plain_language': rule_desc(localized_desc, p, locale),
                    'active_parameters': {k: p[k] for k in keys if k in p}})
    return res


def _rule_parameter_value(value, locale='uk'):
    if not isinstance(value, str):
        return value
    from engine.i18n_keys import UK_CATALOG, localized_catalog

    code = next(
        (key for key, label in (UK_CATALOG.get('parameter_values') or {}).items() if value == label),
        None,
    )
    return (localized_catalog(locale).get('parameter_values') or {}).get(code, value) if code else value


def rule_text(items, locale='uk'):
    from engine.i18n_keys import localized_catalog

    templates = localized_catalog(locale)['rule_text']
    out = []
    for r in items:
        s = templates['header'].format(
            label=r.get('rule_label') or r['rule_name'],
            sheet=r['sheet'],
            columns=', '.join(r['source_columns']),
            description=r['plain_language'],
        )
        if r['active_parameters']:
            settings = templates['setting_separator'].join(
                templates['setting'].format(
                    label=translate_text(locale, ('ui_text', 'gui_text'), PARAM_LABELS.get(key, key)),
                    value=_rule_parameter_value(value, locale),
                )
                for key, value in r['active_parameters'].items()
            )
            s += templates['active_settings'].format(settings=settings)
        out.append(s)
    return '\n\n'.join(out)


def rules_json(items, locale='uk'):
    """Keep stable rule IDs as machine fields and group localized text under display."""
    return [
        {
            **item,
            'locale': locale,
            'display': {
                'label': item['rule_label'],
                'description': item['plain_language'],
                'source_columns': list(item['source_columns']),
            },
        }
        for item in items
    ]


def summary_json_display(locale, status, method, timing_top, top_variants):
    """Localized presentation data alongside the legacy, machine-oriented summary fields."""
    timing_display = []
    for stage, seconds, *_ in timing_top:
        stage_id, label = localized_timing_stage(stage, locale)
        timing_display.append({'stage_id': stage_id, 'stage': label, 'seconds': seconds})
    return {
        'status': translate_text(locale, ('excel_text', 'ui_text'), status),
        'method': translate_text(locale, ('excel_text', 'ui_text'), method),
        'timing_top': timing_display,
        'top_variants': [
            {
                'name': item.get('display', {}).get('name', item.get('name', '')),
                'grade': item.get('display', {}).get('grade', item.get('grade', '')),
                'types': item.get('types'),
                'good': item.get('good'),
            }
            for item in top_variants
        ],
    }


def add_rules_sheet(wb, items, locale='uk'):
    """Append the localized rule catalogue to an output workbook."""
    sheets_map, _ = i18n_maps(locale)
    return add_sheet(
        wb, sheets_map['rules'],
        ['Правило', 'Колонки вхідного файла', 'Опис',
         'Параметри запуску (внутрішні ключі)'],
        [[r['rule_label'], ', '.join(r['source_columns']), r['plain_language'],
          json.dumps({k: _rule_parameter_value(v, locale)
                      for k, v in r['active_parameters'].items()},
                     ensure_ascii=False)]
         for r in items],
        {'Опис': 100, 'Параметри запуску (внутрішні ключі)': 40},
    )


def add_sheet(wb, name, headers, rows, widths=None):
    ws = wb.create_sheet(name)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    ws.freeze_panes = 'A2'
    for cell in ws[1]:
        cell.font = Font(name='Arial', bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='183B56')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name='Arial')
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, min(45, max(12, len(str(h)) + 3)))
    if rows:
        t = Table(displayName=f'T{len(wb.worksheets)}_{uuid.uuid4().hex[:6]}', ref=ws.dimensions)
        t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        ws.add_table(t)
    return ws


def add_i18n_metadata(wb, locale='uk'):
    """Hidden machine-readable map: stable key -> localized sheet/column label."""
    sheets_map, columns_map = i18n_maps(locale)
    ws = wb.create_sheet(I18N_META_SHEET)
    ws.append(['kind', 'key', 'label'])
    ws.append(['meta', 'locale', locale])
    for key, label in SHEET_LABELS_UK.items():
        ws.append(['sheet', key, sheets_map.get(key, label)])
    for key, label in COLUMN_LABELS_UK.items():
        ws.append(['column', key, columns_map.get(key, label)])
    ws.sheet_state = 'hidden'


def customer_values(parts):
    """v3.8.1: значення з вхідного файла (назви деталей, фольга, лаки, кліше, коди) — їх не перекладаємо."""
    out = set()
    for x in parts or []:
        for k, v in x.items():
            if k.startswith('_') or not isinstance(v, str):
                continue
            v = v.strip()
            if v:
                out.add(v)
                out.update(part.strip() for part in re.split(r'[;+]', v) if part.strip())
    return out


def _unique_names(names):
    seen, out = set(), []
    for n in names:
        base = str(n if n not in (None, '') else '—')
        name, i = base, 2
        while name.casefold() in seen:
            name, i = f'{base} ({i})', i + 1
        seen.add(name.casefold())
        out.append(name)
    return out


def localize_result_workbook(path, locale='uk', customer_values=None):
    """Translate display strings after all machine-language checks have finished.

    v3.8.1: the workbook is already built with the run locale (labels, plural
    forms, schemes); this pass translates the remaining fixed texts (problems,
    statuses, self-check, timing), keeps customer data unchanged, renames the
    Excel table columns to the translated headers (otherwise Excel reports a
    damaged file) and translates conditional-format literals.
    """
    from engine.i18n_keys import is_source_locale
    if is_source_locale(locale):
        return

    from openpyxl import load_workbook
    from openpyxl.utils.cell import range_boundaries

    keep = set(customer_values or ())
    path = Path(path)
    sheet_map = localized_sheets(locale)
    names_to_keys = {label: key for key, label in SHEET_LABELS_UK.items()}
    names_to_keys.update({label: key for key, label in sheet_map.items()})
    names_to_keys.update({'Графік варіантів': 'variant_chart', 'Час етапів': 'timing'})
    sheet_map.setdefault('variant_chart', 'Variant chart')
    sheet_map.setdefault('timing', 'Stage timing')
    tr_cell = lambda v: translate_text(locale, ('excel_text', 'ui_text'), v)

    wb = load_workbook(path, rich_text=True)
    tmp = path.with_name(f'.{path.stem}.localized.tmp.xlsx')
    try:
        for ws in wb.worksheets:
            if ws.title == I18N_META_SHEET:
                continue
            source_title = ws.title
            key = names_to_keys.get(source_title)
            if key:
                ws.title = sheet_map.get(key, source_title)
            is_parts = key == 'parts' or source_title == SHEET_LABELS_UK.get('parts')
            for row in ws.iter_rows():
                for cell in row:
                    if not isinstance(cell.value, str):
                        continue
                    if is_parts and cell.row > 1:
                        continue
                    if cell.value.strip() in keep:
                        continue
                    if key == 'schemes':
                        cell.value = translate_schema_abbreviations(locale, cell.value)
                    cell.value = tr_cell(cell.value)
            for table in ws.tables.values():
                try:
                    min_col, min_row, max_col, _ = range_boundaries(table.ref)
                    heads = _unique_names([ws.cell(min_row, c).value for c in range(min_col, max_col + 1)])
                    for c, name in zip(range(min_col, max_col + 1), heads):
                        if ws.cell(min_row, c).value != name:
                            ws.cell(min_row, c).value = name
                    for col, name in zip(table.tableColumns, heads):
                        col.name = name
                except Exception:
                    logging.getLogger('PrintPlan.i18n').debug('table rename failed', exc_info=True)
            for cf in ws.conditional_formatting:
                for rule in cf.rules:
                    if rule.formula:
                        rule.formula = [
                            uregex.sub(r'"([^"]*)"', lambda m: '"' + tr_cell(m.group(1)) + '"', f)
                            for f in rule.formula
                        ]
            if is_rtl(locale):
                ws.sheet_view.rightToLeft = True          # v3.9.0: арабська, іврит, фарсі, урду
            for cell in ws[1]:
                if isinstance(cell.value, str):
                    dim = ws.column_dimensions[cell.column_letter]
                    current = dim.width or 12
                    dim.width = min(60, max(current, len(cell.value) + 3))
        wb.save(tmp)
    finally:
        wb.close()
    os.replace(tmp, path)
    return path


MAT_FILL = {"hologram": "C9DAF8", "rose_gold": "F4C2C2", "silver": "D9D9D9", "gold": "FFD966", "copper": "F4B183", "bronze": "C9A26B", "white": "F2F2F2", "black": "7F7F7F", "burgundy": "C27C7C", "red": "FF9999", "raspberry": "E69AC4", "pink": "FFC7E0", "orange": "FFC48A", "yellow": "FFF2A0", "amber": "FFBF66", "green": "B7E1A1", "turquoise": "A3E4DB", "light_blue": "BDE3FF", "blue": "9DC3E6", "violet": "C9B3E6", "gray": "BFBFBF", "brown": "C8A88A", "beige": "EEDFC4", "pearl": "EEE8F4", "transparent": "FFFFFF"}
MAT_FILL['transparent'] = 'F0F8FF'          # v3.3.4: не біла — біла заливка означає «без фольги»
UNKNOWN_FILL = 'B4A7D6'                 # колір фольги не розпізнано / немає власної заливки
FILL_NAME = {'C9DAF8': 'блакитно-сірий', 'F4C2C2': 'рожевий', 'D9D9D9': 'сірий', 'FFD966': 'жовтий',
             'F4B183': 'оранжево-коричневий', 'C9A26B': 'бронзовий', 'F2F2F2': 'світло-сірий', '7F7F7F': 'темно-сірий',
             'C27C7C': 'бордовий', 'FF9999': 'червоний', 'E69AC4': 'малиновий', 'FFC7E0': 'світло-рожевий',
             'FFC48A': 'помаранчевий', 'FFF2A0': 'лимонний', 'FFBF66': 'бурштиновий', 'B7E1A1': 'зелений',
             'A3E4DB': 'бірюзовий', 'BDE3FF': 'блакитний', '9DC3E6': 'синій', 'C9B3E6': 'бузковий', 'BFBFBF': 'середньо-сірий',
             'C8A88A': 'коричневий', 'EEDFC4': 'бежевий', 'EEE8F4': 'перламутровий', 'F0F8FF': 'ледь блакитний',
             UNKNOWN_FILL: 'фіолетовий', 'FFFFFF': 'білий'}


def foil_fill(x):
    """v3.3.4: заливка клітинки схеми за кольором фольги деталі (білий — без фольги)."""
    if not x.get('Foil'):
        return 'FFFFFF'
    return MAT_FILL.get(x['_Mat'], UNKNOWN_FILL)


def foil_color_label(x, locale='uk'):
    """Return a display label for a material ID or an unrecognized input value."""
    if not x.get('Foil'):
        return None
    if not x.get('_MatKnown', True):
        return localized_foil_material_label('unknown', locale)
    if x['_Mat'] in MAT_FILL:
        return localized_foil_material_label(x['_Mat'], locale)
    return f"{x['_Mat']} (без власної заливки)"


def foil_element_label(x, locale='uk'):
    if not x.get('Foil'):
        return None
    if x.get('FoilColor') and x.get('_MatKnown', True):
        material = foil_color_label(x, locale)
        element = x.get('FoilElement')
        return f'{material} {element}' if element else material
    return x['Foil']


def fill_legend(t, by, locale='uk'):
    """v3.3.4: підпис заливки ЗА ФАКТИЧНИМИ кольорами фольги аркуша."""
    seen = {}
    for n in sorted(t['Counts'], key=lambda n: by[n]['No']):
        x = by[n]
        if not x.get('Foil'):
            continue
        unk = not x.get('_MatKnown', True)
        key = x['Foil'] if unk else x['_Mat']
        material = foil_element_label(x, locale) if unk else foil_color_label(x, locale)
        seen.setdefault(key, f"{material} — {FILL_NAME.get(foil_fill(x), foil_fill(x))}" +
                        (f" ({localized_foil_material_label('unknown', locale)})" if unk else ''))
    if not seen:
        return ''
    return ' · заливка: ' + '; '.join(seen.values()) + '; білий — без фольги'


def uf_border(x):
    """v3.3.4: рамка УФ-лаку: лице — суцільна товста; лише зворот — пунктирна; обидві сторони — подвійна."""
    face, back = bool(x.get('Lacquer_UF')), bool(x.get('HasBack') and x.get('BackUF'))
    return 'both' if face and back else 'face' if face else 'back' if back else None
_GENERIC = re.compile(r'^(emboss|embossing|конгрев|тиснення|лак|lacquer|varnish)\s+', re.I)
CMYK_ORDER = [('cyan', 'C'), ('magenta', 'M'), ('yellow', 'Y'), ('black', 'K')]


def short(value):
    if value is None:
        return None
    s = _GENERIC.sub('', value).strip()
    return s or value


def pantone_labels(x):
    return [x['ColorLabels'][k] for k in sorted(x['Colors']) if k not in CMYK]


def cmyk_label(colors):
    have = [ch for key, ch in CMYK_ORDER if key in colors]
    return ' '.join(have) if have else None


def back_colors_label(x):
    """v3.3.3: фарби звороту деталі (CMYK-літери + Pantone); зворот без фарб — «без фарб»."""
    if not x.get('HasBack'):
        return None
    cols = x.get('BackColors') or ()
    items = [cmyk_label(cols)] + [x['ColorLabels'].get(k, k) for k in sorted(cols) if k not in CMYK]
    return ', '.join(i for i in items if i) or 'без фарб'


def back_label(x):
    """Зворот деталі одним рядком: фарби; обидва прогони лаку ВД; УФ-лак."""
    if not x.get('HasBack'):
        return None
    items = [back_colors_label(x)]
    if x.get('BackVD'):
        items.append('ВД 1: ' + short(x['BackVD']))
    if x.get('BackVD2'):
        items.append('ВД 2: ' + short(x['BackVD2']))
    if x.get('BackUF'):
        items.append('УФ: ' + short(x['BackUF']))
    return '; '.join(items)


def lacquer_text(group):
    """Покриття аркуша по сторонах із розділенням двох прогонів лаку ВД."""
    def side(vk1, vk2, uk, members):
        vd1 = sorted({x[vk1] for x in members if x.get(vk1)})
        vd2 = sorted({x[vk2] for x in members if x.get(vk2)})
        uf = sorted({x[uk] for x in members if x.get(uk)})
        return (f"ВД 1-го прогону: {' / '.join(vd1) or '—'}; "
                f"ВД 2-го прогону: {' / '.join(vd2) or '—'}; УФ: {' / '.join(uf) or '—'}")
    face = side('Lacquer_VD', 'Lacquer_VD2', 'Lacquer_UF', group)
    back = [x for x in group if x.get('HasBack')]
    return face if not back else f'лице: {face} | зворот: {side("BackVD", "BackVD2", "BackUF", back)}'


def effects(x, locale='uk'):
    out = []
    if x['Foil']:
        out.append('Ф: ' + foil_element_label(x, locale))
    if x['Embossing']:
        out.append('К: ' + short(x['Embossing']))
    if x.get('Debossing'):
        out.append('Деб: ' + x['Debossing'])
    if x.get('Lacquer_VD'):                      # v3.3.3: лак ВД лиця — у клітинці, як фарби
        out.append('ВД 1: ' + short(x['Lacquer_VD']))
    if x.get('Lacquer_VD2'):
        out.append('ВД 2: ' + short(x['Lacquer_VD2']))
    if x['Lacquer_UF']:
        out.append('УФ: ' + short(x['Lacquer_UF']))
    cm = cmyk_label(x['Colors'])
    if cm:
        out.append('CMYK: ' + cm)
    pan = pantone_labels(x)
    if pan:
        out.append('P: ' + ', '.join(pan))
    if x.get('HasBack'):                         # v3.3.3: зворот — фарби і лаки окремими рядками
        out.append('Зв: ' + back_colors_label(x))
        if x.get('BackVD'):
            out.append('Зв ВД 1: ' + short(x['BackVD']))
        if x.get('BackVD2'):
            out.append('Зв ВД 2: ' + short(x['BackVD2']))
        if x.get('BackUF'):
            out.append('Зв УФ: ' + short(x['BackUF']))
    return out


def grid_text(ncols, nrows, locale='uk'):
    return (plural_count(locale, 'column', ncols) + ' × '
            + plural_count(locale, 'row', nrows))


def grid_cells(t, p):
    F, S = p['LongSide'], p['ShortSide']
    if t['Rotated']:
        return [[t['Flows'][c][r] for c in range(F)] for r in range(S)]
    return [[t['Flows'][r][c] for c in range(S)] for r in range(F)]


def scheme_header(t, by, p, locale='uk'):
    grid = grid_cells(t, p)
    nrows, ncols = len(grid), len(grid[0])
    flow_text = translate_text(locale, 'excel_text', 'потоки = стовпці ↓' if t['Rotated'] else 'потоки = ряди →')
    orient = grid_text(ncols, nrows, locale) + ', ' + flow_text
    vd1s = sorted({short(by[n]['Lacquer_VD']) for n in t['Counts'] if by[n]['Lacquer_VD']})
    vd2s = sorted({short(by[n].get('Lacquer_VD2')) for n in t['Counts'] if by[n].get('Lacquer_VD2')})
    ufs = sorted({short(by[n]['Lacquer_UF']) for n in t['Counts'] if by[n]['Lacquer_UF']})
    sheet_cm = cmyk_label(set().union(*(set(by[n]['Colors']) for n in t['Counts'])))
    sheet_pan = sorted({lbl for n in t['Counts'] for lbl in pantone_labels(by[n])})
    no_text = translate_text(locale, 'excel_text', 'немає')
    palette = ' + '.join(filter(None, [f'CMYK: {sheet_cm}' if sheet_cm else None,
                                       f"P: {', '.join(sheet_pan)}" if sheet_pan else None])) or no_text
    group = [by[n] for n in t['Counts']]
    back = side_colors(group, 1)
    back_txt = ''
    if any(x.get('HasBack') for x in group):
        bl = [cmyk_label(back)] + sorted({by[n]['ColorLabels'].get(k, k) for n in t['Counts'] for k in by[n].get('BackColors') or ()
                                          if k not in CMYK})
        bk = [x for x in group if x.get('HasBack')]
        bvd = sorted({short(x['BackVD']) for x in bk if x.get('BackVD')})
        bvd2 = sorted({short(x.get('BackVD2')) for x in bk if x.get('BackVD2')})
        buf = sorted({short(x['BackUF']) for x in bk if x.get('BackUF')})
        back_txt = (f" · {translate_text(locale, 'excel_text', 'зворот')}: {len(back)} "
                    f"{translate_text(locale, 'excel_text', 'фарб')} ({', '.join(i for i in bl if i) or translate_text(locale, 'excel_text', 'без фарб')}), "
                    f"{translate_text(locale, 'excel_text', 'ВД 1-го прогону')}: {' / '.join(bvd) or no_text}, "
                    f"{translate_text(locale, 'excel_text', 'ВД 2-го прогону')}: {' / '.join(bvd2) or no_text}, "
                    f"{translate_text(locale, 'excel_text', 'УФ-лак')}: {' / '.join(buf) or no_text}")
    empty_txt = f" · {translate_text(locale, 'excel_text', 'НЕПОВНИЙ')}: {translate_text(locale, 'excel_text', 'порожніх позицій')} {t['Empty']}" if t.get('Empty') else ''
    return (f"{t['SheetTypeID']} — {t['NumSheets']} {translate_text(locale, 'excel_text', 'чистих аркушів')}{empty_txt} · {orient} · "
            f"{translate_text(locale, 'excel_text', 'ВД 1-го прогону')}: {' / '.join(vd1s) if vd1s else no_text} · "
            f"{translate_text(locale, 'excel_text', 'ВД 2-го прогону')}: {' / '.join(vd2s) if vd2s else no_text} · "
            f"{translate_text(locale, 'excel_text', 'УФ-лак')}: {' / '.join(ufs) if ufs else no_text} · "
            f"{translate_text(locale, 'excel_text', 'фарб')}: {t['ColorCount']} ({palette}){back_txt}"
            f"{fill_legend(t, by, locale)}")


LEGEND_HEAD = ['№', 'Деталь', 'Code', 'New Item number', 'Позицій', 'Фольга (колір)', 'Конгрев / Debossing',
               'ВД лак 1-ий прогін (лице)', 'ВД-лак 2-ий прогін (лице)',
               'УФ-лак (лице)', 'CMYK', 'Pantone', 'Зворот: фарби; ВД 1; ВД 2; УФ']


def localized_legend_head(locale='uk'):
    if locale == 'uk':
        return list(LEGEND_HEAD)
    catalog = localized_catalog(locale)
    head = (catalog.get('pdf') or {}).get('legend')
    return list(head) if isinstance(head, list) and len(head) == len(LEGEND_HEAD) else list(LEGEND_HEAD)


def legend_rows(t, by, locale='uk'):
    out = []
    for x in sorted({by[n]['No']: by[n] for n in t['Counts']}.values(), key=lambda x: x['No']):
        emb = ' / '.join(filter(None, [x['Embossing'], x.get('Debossing')])) or '—'
        pan = ', '.join(pantone_labels(x)) or '—'
        out.append([f"#{x['No']:02d}", x['PartName'], x.get('Code') or '—', x.get('NewItem') or '—',
                    t['Counts'][x['PartName']], f"{foil_element_label(x, locale)} ({foil_color_label(x, locale)})" if x['Foil'] else '—',
                    emb, x.get('Lacquer_VD') or '—', x.get('Lacquer_VD2') or '—',
                    x['Lacquer_UF'] or '—', cmyk_label(x['Colors']) or '—', pan, back_label(x) or '—'])
    return out


def draw_schemes(wb, types, by, p, locale='uk'):
    ws = wb.create_sheet(localized_sheets(locale)['schemes'])
    ws.sheet_view.showGridLines = False
    thin = Side(style='thin', color='7F7F7F')
    uvside = Side(style='thick', color='2F5597')
    uvback = Side(style='mediumDashed', color='2F5597')      # v3.3.4: УФ-лак лише на звороті
    uvboth = Side(style='double', color='2F5597')            # v3.3.4: УФ-лак з обох сторін
    ws['A1'] = translate_text(locale, 'excel_text', 'Схеми аркушів: позиції деталей незмінні протягом усього тиражу. #№ = номер деталі (легенда праворуч).')
    ws['A1'].font = Font(name='Arial', bold=True, size=12)
    uk_scheme_note = ('Ф: — тиснення фольгою (заливка — колір фольги, розшифровка в заголовку кожного аркуша і в легенді; '
                'білий — без фольги, фіолетовий — колір не розпізнано). К: — конгрев (кліше). ВД 1: / ВД 2: — лаки ВД '
                'відповідно першого / другого прогонів на лиці. '
                'УФ: — УФ-лак лиця. Синя рамка: суцільна товста — УФ лиця, пунктирна — УФ лише звороту, подвійна — УФ з '
                'обох сторін. CMYK: — тріадні '
                'фарби деталі (відсутня літера — фарби немає). P: — Pantone. Зв: — фарби звороту; Зв ВД 1: / Зв ВД 2: / Зв УФ: — '
                'лаки звороту. Лаки обох сторін — також у заголовку аркуша.')
    ws['A2'] = translate_text(locale, 'excel_text', uk_scheme_note)
    ws['A2'].font = Font(name='Arial', italic=True, size=9)
    ws.column_dimensions['A'].width = 3
    # Ширина сітки залежить від кількості потоків/деталей у потоці (будь-яка сітка): легенда завжди праворуч
    # після порожнього стовпця-розділювача, тому сітка і легенда ніколи не накладаються.
    max_cols = max((len(grid_cells(t, p)[0]) for t in types), default=1)
    gap = 2 + max_cols                                   # порожній стовпець між схемою і легендою
    leg = [get_column_letter(gap + 1 + i) for i in range(len(LEGEND_HEAD))]
    cell_w = 24 if max_cols <= 7 else max(14, int(24 * 7 / max_cols))
    for c in range(2, gap):
        ws.column_dimensions[get_column_letter(c)].width = cell_w
    ws.column_dimensions[get_column_letter(gap)].width = 3
    if locale == 'de':
        legend_widths = (8, 42, 16, 22, 9, 34, 34, 30, 24, 18, 22, 38, 44)
    elif locale == 'en':
        legend_widths = (7, 40, 15, 20, 8, 32, 32, 28, 22, 16, 20, 36, 40)
    else:
        legend_widths = (6, 38, 14, 18, 7, 30, 30, 22, 16, 11, 18, 32, 36)
    for col, w in zip(leg, legend_widths):
        ws.column_dimensions[col].width = w
    row = 4
    for t in types:
        grid = grid_cells(t, p)
        nrows, ncols = len(grid), len(grid[0])
        ws.cell(row, 2, scheme_header(t, by, p, locale)).font = Font(name='Arial', bold=True)
        row += 1
        for r in range(nrows):
            lines = max(len(effects(by[n], locale)) if n != EMPTY else 1 for n in grid[r]) + 1
            ws.row_dimensions[row + r].height = max(30, 13 * lines + 6)
            for c in range(ncols):
                if grid[r][c] == EMPTY:              # v3.0.8: порожня позиція неповного аркуша
                    cell = ws.cell(row + r, 2 + c, EMPTY_CELL)
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.font = Font(name='Arial', size=8, italic=True, color='808080')
                    cell.fill = PatternFill('lightGray', fgColor='D9D9D9')
                    ds = Side(style='dashed', color='A6A6A6')
                    cell.border = Border(left=ds, right=ds, top=ds, bottom=ds)
                    continue
                x = by[grid[r][c]]
                fx = effects(x, locale)
                cell = ws.cell(row + r, 2 + c, f"#{x['No']:02d}\n" + ('\n'.join(fx) if fx else '—'))
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.font = Font(name='Arial', size=8, bold=bool(fx))
                cell.fill = PatternFill('solid', fgColor=foil_fill(x))
                s = {'face': uvside, 'back': uvback, 'both': uvboth}.get(uf_border(x), thin)
                cell.border = Border(left=s, right=s, top=s, bottom=s)
        lr = row
        legend_head = localized_legend_head(locale)
        ws.row_dimensions[lr].height = 42 if locale != 'uk' else 34
        for col, h in zip(leg, legend_head):
            ws[f'{col}{lr}'] = h
            ws[f'{col}{lr}'].font = Font(name='Arial', bold=True, size=8)
            ws[f'{col}{lr}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        lr += 1
        for vals in legend_rows(t, by, locale):
            for col, v in zip(leg, vals):
                ws[f'{col}{lr}'] = v
                ws[f'{col}{lr}'].font = Font(name='Arial', size=8, bold=(col == leg[0]))
            lr += 1
        row = max(row + nrows, lr) + 1
        ws.row_breaks.append(Break(id=row))      # each sheet type starts on a new printed page
        row += 1
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_area = f'A1:{leg[-1]}{max(row, 4)}'
    ws.print_title_rows = '1:2'
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    return ws


def counts_text(items):
    return '; '.join(f'{k}:{v}' for k, v in items.items()) if items else '—'


def show_value(k, v):
    return f'{v:g} %' if k in PCT_KEYS else v


RED_POS = InlineFont(rFont='Arial', color='C00000', b=True)
BLACK = InlineFont(rFont='Arial')
# v3.0.7: приладка і «видати аркушів» у результат не виводяться (раніше — приховані колонки); розрахунок їх враховує
TYPES_HEAD = ['Тип аркуша', 'Деталі на аркуші (№ назва:позицій)', 'Чистих аркушів', 'Орієнтація',
              'Code:позицій', 'New Item number:позицій', 'К-сть фарб', 'Фарби', 'Лаки',
              'Лак ВД 1-ий прогін', 'Лак ВД 1-ий прогін: деталі',
              'Лак ВД 2-ий прогін', 'Лак ВД 2-ий прогін: деталі',
              'УФ-лак: позицій', 'УФ-лак: типи', 'УФ-лак: деталі',
              'Фольга: позицій', 'Фольга: матеріали', 'Фольга: типи', 'Фольга: деталі', 'Потоків з фольгою',
              'Конгрев: позицій', 'Конгрев: типи', 'Конгрев: деталі',
              'Зі зворотом: позицій', 'Зворот: деталі', 'Debossing: позицій', 'Debossing: деталі', 'Порожніх позицій']
DETAIL_COLS = ('Лак ВД 1-ий прогін: деталі', 'Лак ВД 2-ий прогін: деталі',
               'УФ-лак: деталі', 'Фольга: деталі', 'Конгрев: деталі', 'Зворот: деталі', 'Debossing: деталі')
SUMMARY_TYPES_COUNT, SUMMARY_TYPES_LIST = 'Типів аркушів з деталлю', 'На типах аркушів'
CLICHE_HEAD = ['Кліше фольги (вхід)', 'Макс. позицій на одному типі', 'Докупити кліше']      # v3.0.8
EMB_CLICHE_HEAD = ['Кліше конгреву (вхід)', 'Докупити кліше конгреву']                       # v3.10.0


def positions_rich(items):
    """[(текст, позицій)] -> клітинка: кожна деталь з нового рядка, «:позицій» червоним."""
    rt = CellRichText()
    for i, (label, cnt) in enumerate(items):
        rt.append(TextBlock(BLACK, ('\n' if i else '') + str(label)))
        rt.append(TextBlock(RED_POS, f':{cnt}'))
    return rt


def rich_or_dash(items):
    """Кожен елемент з нового рядка, «:позицій» червоним; порожньо — «—»."""
    return positions_rich(items) if items else '—'


def hide_columns(ws, headers):
    """Колонки приховано, а не видалено: дані потрібні самоперевірці й доступні через «Показати»."""
    for i, c in enumerate(ws[1], 1):
        if c.value in headers:
            ws.column_dimensions[get_column_letter(i)].hidden = True


def _diag(v):
    """v3.6.7: число діагностики фази B для листа «Резерв типів» (ціле, якщо дробової частини немає)."""
    if v is None:
        return '—'
    return int(v) if float(v).is_integer() else round(v, 1)


def build_workbook(parts, p, types, info, problems, issues, scenarios, locale='uk'):
    sheets_map, columns_map = i18n_maps(locale)
    by = {x['PartName']: x for x in parts}
    qty = printed(types)
    wb = Workbook()
    wb.remove(wb.active)
    rows = []
    for i, t in enumerate(types, 1):
        t['SheetTypeID'] = f'T{i}'
        mr, nrm, grp = makeready(t['ColorCount'], t['NumSheets'], p)
        t['Makeready'], t['Issue'] = mr, t['NumSheets'] + mr
        names = [n for fl in t['Flows'] for n in fl if n != EMPTY]
        group = [by[n] for n in t['Counts']]
        lab = {}
        for x in group:
            lab.update(x['ColorLabels'])
        face_l = sorted(lab.get(k, k) for k in side_colors(group, 0))
        back_l = sorted(lab.get(k, k) for k in side_colors(group, 1))
        has_back = any(x.get('HasBack') for x in group)
        colors_txt = '; '.join(face_l) if not has_back else f"лице: {'; '.join(face_l) or '—'} | зворот: {'; '.join(back_l) or '—'}"
        # Лак ВД: облік позицій окремо для кожного прогону і сторони.
        vd1_face, vd1_back = Counter(), Counter()
        vd2_face, vd2_back = Counter(), Counter()
        for n, c in t['Counts'].items():
            if by[n]['Lacquer_VD']:
                vd1_face[by[n]['Lacquer_VD']] += c
            if by[n].get('HasBack') and by[n].get('BackVD'):
                vd1_back[by[n]['BackVD']] += c
            if by[n].get('Lacquer_VD2'):
                vd2_face[by[n]['Lacquer_VD2']] += c
            if by[n].get('HasBack') and by[n].get('BackVD2'):
                vd2_back[by[n]['BackVD2']] += c
        vd1_items = [(k, v) for k, v in sorted(vd1_face.items())] + [('зворот: ' + k, v) for k, v in sorted(vd1_back.items())]
        vd2_items = [(k, v) for k, v in sorted(vd2_face.items())] + [('зворот: ' + k, v) for k, v in sorted(vd2_back.items())]
        grid = grid_cells(t, p)
        orient = grid_text(len(grid[0]), len(grid), locale)
        uf = Counter(by[n]['Lacquer_UF'] for n in names if by[n]['Lacquer_UF'])
        uf_back = Counter()                         # v3.3.3: УФ-лак звороту — окремими рядками «зворот: …:позицій»
        for n, c in t['Counts'].items():
            if by[n].get('HasBack') and by[n].get('BackUF'):
                uf_back[by[n]['BackUF']] += c
        uf_items = sorted(uf.items()) + [('зворот: ' + k, v) for k, v in sorted(uf_back.items())]
        uf_parts = sorted({n for n in names if by[n]['Lacquer_UF']}, key=lambda n: by[n]['No'])
        foil = Counter(foil_element_label(by[n], locale) for n in names if by[n]['Foil'])
        mats = Counter(localized_foil_material_label(by[n]['_Mat'], locale)
                       for n in names if by[n]['_Mat'])
        emb = Counter(by[n]['Embossing'] for n in names if by[n]['Embossing'])
        items = sorted(t['Counts'].items(), key=lambda kv: by[kv[0]]['No'])

        def det(pred):                  # v3.0.7: «#16:21» — номер деталі і (червоним) її позицій на аркуші
            return rich_or_dash([(f"#{by[n]['No']:02d}", c) for n, c in items if pred(by[n])])
        rows.append([t['SheetTypeID'],
                     positions_rich([(f"#{by[n]['No']:02d} {n}", c) for n, c in items]),
                     t['NumSheets'], orient,
                     positions_rich([(by[n].get('Code') or '—', c) for n, c in items]),
                     positions_rich([(by[n].get('NewItem') or '—', c) for n, c in items]),
                     t['ColorCount'], colors_txt, lacquer_text(group),
                     rich_or_dash(vd1_items), det(lambda x: x['Lacquer_VD'] or (x.get('HasBack') and x.get('BackVD'))),
                     rich_or_dash(vd2_items), det(lambda x: x.get('Lacquer_VD2') or (x.get('HasBack') and x.get('BackVD2'))),
                     sum(uf.values()), rich_or_dash(uf_items), det(lambda x: x['Lacquer_UF'] or (x.get('HasBack') and x.get('BackUF'))),
                     sum(foil.values()), counts_text(mats), rich_or_dash(sorted(foil.items())), det(lambda x: x['Foil']),
                     sum(m is not None for m in t['FlowMat']),
                     sum(emb.values()), rich_or_dash(sorted(emb.items())), det(lambda x: x['Embossing']),
                     sum(c for n, c in t['Counts'].items() if by[n].get('HasBack')), det(lambda x: x.get('HasBack')),
                     sum(c for n, c in t['Counts'].items() if by[n].get('Debossing')), det(lambda x: x.get('Debossing')),
                     t.get('Empty', 0)])
        n_, g_, exact = norm_pct(t['ColorCount'], t['NumSheets'], p)
        if not exact:
            issues.append(['', t['SheetTypeID'], f"Немає норм приладки для {t['ColorCount']} фарб — взято групу {g_} фарб",
                           'Увімкніть у файлі норм машину потрібної колірності (колонка «Активно»)'])
    ws_t = add_sheet(wb, sheets_map['types'], TYPES_HEAD, rows,
              {'Деталі на аркуші (№ назва:позицій)': 60, 'Code:позицій': 18, 'New Item number:позицій': 22,
               'Фарби': 34, 'Лаки': 45, 'Лак ВД 1-ий прогін': 30, 'Лак ВД 2-ий прогін': 30,
               'УФ-лак: типи': 26, 'УФ-лак: деталі': 48, 'Фольга: типи': 40, 'Конгрев: типи': 40})
    ws_t.freeze_panes = 'C2'                 # v3.0.7: закріплено «Тип аркуша» і «Деталі на аркуші»
    draw_schemes(wb, types, by, p, locale)
    names = [x['PartName'] for x in parts]
    add_sheet(wb, sheets_map['matrix'], ['Тип аркуша', 'Чистих аркушів'] + names,
              [[t['SheetTypeID'], t['NumSheets']] + [t['Counts'].get(n, 0) * t['NumSheets'] for n in names] for t in types])
    ps_rows, soft_n, stock_n, buy_total, buy_emb_total = [], 0, 0, 0, 0
    flagged = {r[1] for r in problems}
    on_types = part_type_map(types)                    # v3.0.6: на яких типах аркушів стоїть деталь
    lim = types_limit(p)
    cl = classify(types, parts, p)
    for x in parts:
        lo, hi = bounds(x, p)
        pr = qty[x['PartName']]
        tp, tm = part_tol(x, p)
        tol = f'+{tp * 100:g} / −{tm * 100:g}' + (' (індивідуальний)' if x.get('PartTolPlusPct') is not None
                                                   or x.get('PartTolMinusPct') is not None else '')
        if is_stock(x, p):
            tol += ' · на склад: угору без обмеження'
        if cl[x['PartName']] == 'ok':
            st = 'OK'
        elif cl[x['PartName']] == 'stock':
            st = 'На склад'
            stock_n += 1
        elif cl[x['PartName']] == 'soft':
            st = 'У допуску'
            soft_n += 1
        else:
            st = ('Не розміщено (див. «Проблеми»)' if pr == 0 else 'Недодрук понад допуск' if pr < lo else 'Надтираж понад допуск' if pr > hi or pr == 0 else
                  f'У допуску, але понад {deviators_allowed(p)} дет.')
            if x['PartName'] not in flagged:
                problems.append(['', x['PartName'], f'{st}: надруковано {pr}, дозволено {lo}–{hi}',
                                 violation_reason(x, pr, lo, hi, p, types)])
        maxpos = max((types[i]['Counts'][x['PartName']] for i in on_types[x['PartName']]), default=0)
        if x['Foil']:
            have = x.get('_FoilMax')
            buy = max(0, maxpos - have) if have is not None else 0
            buy_total += buy
            cliche = [have if have is not None else 'без обмеження', maxpos, buy]
        else:
            cliche = ['—', maxpos if x.get('Embossing') else '—', '—']
        if x.get('Embossing'):                                    # v3.10.0: кліше конгреву
            have_e = x.get('_EmbMax')
            buy_e = max(0, maxpos - have_e) if have_e is not None else 0
            buy_emb_total += buy_e
            cliche += [have_e if have_e is not None else 'без обмеження', buy_e]
        else:
            cliche += ['—', '—']
        ps_rows.append([x['No'], x['Code'], x['PartName'], x['RequiredQty'], lo, hi if hi < STOCK_HI else 'без обмеження',
                        pr, pr - x['RequiredQty'], (pr - x['RequiredQty']) / x['RequiredQty'], st, tol,
                        len(on_types[x['PartName']]),
                        ', '.join(types[i]['SheetTypeID'] for i in on_types[x['PartName']]) or '—'] + cliche)
    ws = add_sheet(wb, sheets_map['summary'], ['№', 'Код', 'Деталь', 'Замовлено, шт', 'Мінімум за допуском, шт',
                                           'Максимум за допуском, шт', 'Надруковано, шт', 'Відхилення, шт', 'Відхилення, %', 'Статус',
                                           'Допуск деталі, %', SUMMARY_TYPES_COUNT, SUMMARY_TYPES_LIST] + CLICHE_HEAD + EMB_CLICHE_HEAD, ps_rows,
                   {'Деталь': 38, 'Допуск деталі, %': 22, SUMMARY_TYPES_COUNT: 18, SUMMARY_TYPES_LIST: 22})
    for r in ws.iter_rows(min_row=2):
        r[1].number_format = '@'
        r[8].number_format = '0.0%'
        if lim > 0 and isinstance(r[11].value, int) and r[11].value > lim:
            r[11].fill = PatternFill('solid', fgColor='FFC7CE')
        for ci in (15, 17):                                       # «Докупити кліше» фольги і конгреву (v3.10.0)
            if isinstance(r[ci].value, int) and r[ci].value > 0:
                r[ci].fill = PatternFill('solid', fgColor='FFEB9C')
    good = sum(t['NumSheets'] for t in types)
    mrs = sum(t['Makeready'] for t in types)
    status = 'Є порушення' if problems else (f'OK (у допуску: {soft_n} з {deviators_allowed(p)})' if soft_n else 'OK')
    yes = lambda b: 'Так' if b else 'Ні'
    metrics = [('Версія програми', VERSION), ('Статус', status), ('Самоперевірка', 'виконується…'),
               ('Кількість типів аркушів', len(types)), ('Метод розрахунку', info['method']),
               ('Розв’язувачі (доступні)', info['backends']),
               ('Розв’язувачі (недоступні)', info.get('backends_missing') or '—'),
               ('Ядер процесора', os.cpu_count() or '—'),
               ('Відтворюваний результат (детермінований режим)', info['solver_cfg'].get('deterministic', '—')),
               ('Потоків CP-SAT', info['solver_cfg'].get('workers', '—')),
               ('Кеш розв’язків', info['solver_cfg'].get('use_cache', '—')),
               ('Груп зі стартом із кешу', sum(1 for r in info.get('reserve', []) if 'старт із кешу' in str(r.get('note')))),
               ('Версії розв’язувачів', info.get('versions', '—')),
               ('Звірка з іншим ПК', 'однаковий результат гарантовано лише при: однакових вхідному файлі, файлі налаштувань, '
                'версіях розв’язувачів і «Кеш розв’язків» = Ні (або очищеному кеші) на обох ПК'),
               ('Розкладок у пулі (усі групи)', sum(r.get('pool') or 0 for r in info.get('reserve', []))),
               ('Груп сумісних деталей', info['groups']),
               ('Нижня межа кількості типів (гарантована)', info['lower_bound']),
               ('Розрив до нижньої межі, типів', len(types) - info['lower_bound']),
               ('Мінімум типів доведено глобально', yes(len(types) == info['lower_bound'] and info['proven_all'])),
               ('Типів у евристиці', info['heuristic_types']),
               ('Кількість порушень', len(problems)),
               ('Деталей з тиражем ≠ замовленому (у допуску)', soft_n),
               ('Дозволено таких деталей (N)', deviators_allowed(p)),
               ('Найбільше типів аркушів для однієї деталі (факт)', max((len(v) for v in on_types.values()), default=0)),
               ('Деталі на склад (перелік)', ', '.join(f"#{by[n]['No']:02d}" for n in sorted(p['StockParts'] & set(by),
                key=lambda n: by[n]['No'])) if p['StockEnabled'] == 'Так' else '—'),
               ('Деталей з надлишком на склад', stock_n),
               ('Надлишок на склад, шт', sum(max(0, qty[x['PartName']] - x['RequiredQty']) for x in parts if is_stock(x, p))),
               ('Неповних типів аркушів (порожні позиції)', sum(1 for t in types if t.get('Empty'))),
               ('Порожніх позицій усього', sum(t.get('Empty', 0) for t in types)),
               ('Докупити кліше фольги усього, шт', buy_total),
               ('Докупити кліше конгреву усього, шт', buy_emb_total),
               ('Чистих аркушів', good),
               ('Надтираж усього, шт', sum(max(0, qty[n] - by[n]['RequiredQty']) for n in names)),
               ('Недодрук усього, шт', sum(max(0, by[n]['RequiredQty'] - qty[n]) for n in names)),
               ('Перепідбір тиражів після злиття', info['repack']), ('Оброблено деталей', len(parts)),
               ('Контрольна сума вхідного файла (SHA-256)', info.get('input_hash', '—')),
               ('Час розрахунку, с', info.get('elapsed', '—'))]
    metrics += [(PARAM_LABELS[k], show_value(k, p[k])) for k in DEFAULTS]
    metrics += [(label, info['solver_cfg'][k]) for k, (label, lo, hi) in SOLVER_LIMITS.items()]
    add_sheet(wb, sheets_map['check'], ['Показник', 'Значення'], metrics, {'Показник': 48, 'Значення': 60})
    rv = []
    for r in info.get('reserve', []):
        rv.append([r['no'], len(r['comp']), sum(x['RequiredQty'] for x in r['comp']),
                   ', '.join(f"#{x['No']:02d}" for x in r['comp']), r['heur'], r['final'],
                   r['glb'], r['model_min'] if r['model_min'] is not None else '—', r['proof'],
                   r['final'] - r['glb'], r.get('lb_why', '—'), r.get('pool') or '—', r['note'], r['advice'],
                   _diag(r.get('phase_b_objective')), _diag(r.get('phase_b_bound')),
                   f"{r['phase_b_gap_pct']:.2f} %" if r.get('phase_b_gap_pct') is not None else '—'])
    add_sheet(wb, sheets_map['reserve'], ['Група', 'Деталей', 'Тираж, шт', 'Деталі (№)', 'Типів (евристика)', 'Типів (результат)',
                                      'Нижня межа (гарантована)', 'Мінімум групи (точна модель)', 'Мінімум доведено',
                                      'Резерв до нижньої межі, типів', 'Що визначає нижню межу', 'Розкладок у пулі',
                                      'Стан розрахунку', 'Що прибере тип (порадник)', 'Фаза B CP-SAT: ціль',
                                      'Фаза B CP-SAT: нижня межа', 'Фаза B CP-SAT: розрив'], rv,
              {'Деталі (№)': 30, 'Стан розрахунку': 34, 'Мінімум доведено': 24, 'Що прибере тип (порадник)': 120,
               'Фаза B CP-SAT: ціль': 16, 'Фаза B CP-SAT: нижня межа': 16, 'Фаза B CP-SAT: розрив': 14})
    if info.get('blocking'):
        add_sheet(wb, sheets_map['blocking'], ['Група A', 'Група B', 'Деталі A', 'Деталі B', 'Пар деталей',
                                           'Що блокує (пар: правило)', 'Перемикачі, що можуть зняти блокування', 'Висновок'],
                  info['blocking'], {'Деталі A': 22, 'Деталі B': 22, 'Що блокує (пар: правило)': 60,
                                     'Перемикачі, що можуть зняти блокування': 40, 'Висновок': 50})
    if info.get('price'):
        ws_p = add_sheet(wb, sheets_map['price'], ['Типів аркушів', 'Чистих аркушів', 'Надтираж, шт',
                                               'Різниця від основного, аркушів', 'Аркушів за кожен прибраний тип',
                                               'Розподіл типів по групах', 'Парето (серед знайдених)', 'Примітка',
                                               'Статус (v3.3.0)'],
                         info['price'], {'Розподіл типів по групах': 40, 'Примітка': 60, 'Статус (v3.3.0)': 34})
        for r in ws_p.iter_rows(min_row=2):
            if r[6].value == 'так':
                for c in r:
                    c.fill = PatternFill('solid', fgColor='C6EFCE')
    by_no = {x['PartName']: x for x in parts}
    tid = {id(t): t.get('SheetTypeID') for t in types}
    if info.get('alternatives') is not None and info.get('alt_requested'):   # v3.1.0 (8)
        arows, last = [], None
        for i, (gno, base, alt) in enumerate(info['alternatives'], 1):
            pb, pa = POOL.pair_set(base), POOL.pair_set(alt)
            tag = lambda pr: '+'.join(sorted(f"#{by_no[n]['No']:02d}" for n in pr))
            new, gone = sorted(tag(x) for x in pa - pb), sorted(tag(x) for x in pb - pa)
            cb, ca = sum(t['NumSheets'] for t in base), sum(t['NumSheets'] for t in alt)
            what = (f"типів {len(alt)} (як основний: {', '.join(str(tid.get(id(t)) or '?') for t in base)}); "
                    f"чистих аркушів {ca} ({ca - cb:+d}); нові пари: {', '.join(new[:6]) or '—'}"
                    + (f' (+{len(new) - 6})' if len(new) > 6 else '') + f"; розділено пар: {len(gone)}")
            for j, t in enumerate(sorted(alt, key=lambda t: -t['NumSheets']), 1):
                items = sorted(t['Counts'].items(), key=lambda kv: by_no[kv[0]]['No'])
                arows.append([f'А{i}', gno, f'А{i}-{j}', t['NumSheets'],
                              positions_rich([(f"#{by_no[n]['No']:02d} {n}", c) for n, c in items]),
                              what if j == 1 else ''])
        if not arows:
            arows = [['—', '—', '—', '—', 'Інших розкладок не знайдено', info.get('alt_note') or '—']]
        add_sheet(wb, sheets_map['alts'], ['Альтернатива', 'Група', 'Тип', 'Чистих аркушів', 'Деталі на аркуші (№ назва:позицій)',
                                       'Порівняно з основним'], arows,
                  {'Деталі на аркуші (№ назва:позицій)': 60, 'Порівняно з основним': 70})
    brows = []
    Y, U = POOL.YES, POOL.UNKNOWN
    for gno, k, x, a, b in sorted(info.get('blockers') or [], key=lambda r: (Y not in (r[3], r[4]), r[0], r[2]['No'])):
        concl = ('основний план не мінімальний для цієї групи за ліміт часу — збільште «Основний розрахунок: ліміт на '
                 'одну групу» або режим «Важкий»' if a == POOL.FREE else
                 'прибирає 1 тип' if Y in (a, b) else
                 'не встановлено — збільште ліміт «Що заважає» і перерахуйте' if U in (a, b) else 'не допомагає (доведено)')
        brows.append([gno, k, f"#{x['No']:02d}", x['PartName'], a, b,
                      concl + (' — дайте деталі «на склад» / ширший допуск угору' if a == Y else
                               ' — надрукуйте деталь окремо або в іншому замовленні' if b == Y else '')])
    for r in (scenarios or {}).get('rows', [])[1:]:
        s_ = r.get('s')
        m_ = (scenarios or {}).get('main') or {}
        if s_ and not s_['viol'] and s_['types'] < m_.get('types', 0) and r.get('apply') and len(r['apply']) == 1:
            brows.append(['—', m_['types'], 'правило', r['name'], '—', '—',
                          f"{s_['types'] - m_['types']:+d} тип., чистих аркушів {s_['good'] - m_['good']:+d}"])
    if info.get('blockers') is not None or brows:
        add_sheet(wb, sheets_map['blockers'], ['Група', 'Типів у групі', '№', 'Деталь / правило',
                                           'Без ліміту допуску вгору (на склад)', 'Без цієї деталі', 'Висновок'],
                  brows or [['—', '—', '—', 'Скоротити тип окремою деталлю чи правилом не вдалося', '—', '—', '—']],
                  {'Деталь / правило': 44, 'Висновок': 60})
    if scenarios:                                   # v3.0.5: «Варіанти розрахунку» + «Графік варіантів»
        from engine import variants
        variants.write_sheets(wb, scenarios, locale=locale)
    add_sheet(wb, sheets_map['problems'], ['Рядок', 'Деталь', 'Повідомлення', 'Причина / що змінити'],
              issues + problems or [['', '', 'Проблем не виявлено', '—']],
              {'Повідомлення': 60, 'Деталь': 38, 'Причина / що змінити': 80})
    lab = lambda x, key: '; '.join(x['ColorLabels'].get(c, c) for c in x.get(key) or ()) or None
    add_sheet(wb, sheets_map['parts'], ['№'] + [FIELD_UA[k] for k in FIELDS] +
              ['Фарби (зворот)', 'ВД лак 1-ий прогін (зворот)', 'ВД-лак 2-ий прогін (зворот)',
               'УФ-лак (зворот)', 'Матеріал фольги'],
              [[x['No']] + [foil_element_label(x, locale) if k == 'Foil' else
                            x[k] if k != 'Colors' else lab(x, 'Colors') for k in FIELDS]
               + [lab(x, 'BackColors'), x.get('BackVD'), x.get('BackVD2'), x.get('BackUF'),
                  localized_foil_material_label(x['_Mat'], locale) if x['_Mat'] else None]
                for x in parts], {'Деталь': 38})
    return wb, status, good, mrs


# ---------------- planning: heuristic + exact models ----------------

def plan_key(ts, parts, p):
    """v3.3.0 — канонічна ієрархія (погоджена з користувачем), однакова в усіх частинах розрахунку:
    поза допуском / 0 шт → їх величина → деталей понад N → МІНІМУМ ТИПІВ → порожні позиції (неповний аркуш) →
    менше деталей з допуском (у межах N) → аркуші з приладкою → менший розкид (сума квадратів відхилень).
    v3.6.0: класифікація рахується один раз (раніше — двічі)."""
    cl, sc = _plan_core(ts, parts, p)
    return (sc[0], sc[1], sc[2], len(ts), sum(int(t.get('Empty') or 0) for t in ts),
            sum(v == 'soft' for v in cl.values()), sc[4], sc[5])


def switch_advice(comp, others, p):
    out = []
    tries = [(k, YES) for k in MIX_KEYS if p[k] == NO]
    tries += [('EmbossMode', m) for m in EMB_MODES[EMB_MODES.index(p['EmbossMode']) + 1:]]
    tries += [('DebossMode', m) for m in DEB_MODES[DEB_MODES.index(p['DebossMode']) + 1:]]
    for k, val in tries:
        q = with_overrides(p, {k: val})
        inside = sum(1 for i in range(len(comp)) for j in range(i + 1, len(comp))
                     if not compatible([comp[i], comp[j]], p) and compatible([comp[i], comp[j]], q))
        outside_ = sum(1 for x in comp for y in others if compatible([x, y], q))
        if inside or outside_:
            out.append(f'«{SWITCH_LABEL[k]}» = {val}: +{inside} пар у групі, +{outside_} пар з іншими групами '
                       f'(див. «Варіанти розрахунку» і «Блокування груп»)')
    return out


def types_word(n):
    n = int(n)
    if n % 10 == 1 and n % 100 != 11:
        return f'{n} тип'
    if 2 <= n % 10 <= 4 and not 12 <= n % 100 <= 14:
        return f'{n} типи'
    return f'{n} типів'


def advisor(comp, p, cfg, n_types, lb, backend):
    """Найменші поступки допуском, що прибирають один тип у групі (модель з м’якими межами допуску).
    v3.6.2: backend 'cpsat' — OR-Tools CP-SAT (ліміт у детермінованому часі: у відтворюваному режимі однаковий
    результат на будь-якому ПК); PuLP/HiGHS/CBC — лише запасний, коли CP-SAT не встановлено (ліміт у секундах).
    Повертає (текст, {'A': {деталь: [+%, −%]}, 'plan_A': типи, 'B': ..., 'plan_B': ...})."""
    if n_types <= max(1, lb):
        return (f'Менше ніж {types_word(lb)} неможливо: стільки деталей групи попарно несумісні (фарби, лаки, фольга, конгрев).', {})
    if not backend:
        return ('Порадник потребує OR-Tools CP-SAT або PuLP (HiGHS / CBC) — запустіть 01_install_dependencies.bat.', {})
    by = {x['PartName']: x for x in comp}
    out, struct = [], {}
    t_adv = cfg.get('advisor_time_limit_sec', 10)
    for side, key, title in (('over', 'A', 'А — лише надлишок'), ('under', 'B', 'Б — лише недодрук')):
        if backend == 'cpsat':
            res = cpsat_solver.solve_group(comp, p, n_types - 1, t_adv, None, None, int(cfg.get('workers', 8)), soft=side)
        else:
            res = exact_solver.solve_group(comp, p, n_types - 1, t_adv, ('advisor', side), backend=backend)
        if not res['types']:
            out.append(f'Варіант {title}: ' + (
                'неможливо навіть з поступками до 50 % тиражу (доведено)' if res.get('state') == 'infeasible'
                else 'не встановлено за ліміт часу порадника (поступки до 50 % тиражу)'))
            continue
        items, tol = [], {}
        for name, (o, u) in sorted(res['dev'].items(), key=lambda kv: by[kv[0]]['No']):
            x = by[name]
            lo, hi = bounds(x, p)
            tp, tm = part_tol(x, p)
            if o:
                need = math.ceil(((hi + o) / x['RequiredQty'] - 1) * 100 - 1e-9)
                items.append(f"#{x['No']:02d} {name}: допуск угору ≥ {need} % (зараз {tp * 100:g} %, +{o} шт)")
                tol.setdefault(name, [None, None])[0] = need
            if u:
                need = math.ceil((1 - (lo - u) / x['RequiredQty']) * 100 - 1e-9)
                items.append(f"#{x['No']:02d} {name}: допуск униз ≥ {need} % (зараз {tm * 100:g} %, −{u} шт)")
                tol.setdefault(name, [None, None])[1] = need
        if tol:
            struct[key] = tol
            struct['plan_' + key] = res['types']
        out.append(f'Варіант {title}: ' + ('; '.join(items) if items else 'поступки не потрібні — збільште ліміт часу точної моделі'))
    return ((f'Щоб отримати {types_word(n_types - 1)} замість {n_types}: ' + ' || '.join(out) +
             '. Індивідуальний допуск — колонки PartTolPlusPct / PartTolMinusPct, або режим «мінімум типів».'), struct)


BACKEND_UA = {'cpsat': 'OR-Tools CP-SAT', 'highs': 'PuLP/HiGHS', 'cbc': 'PuLP/CBC'}


def solver_config(settings):
    """Solver settings with validated time limits (whole or decimal seconds, «30», «30 с», «7,5»)."""
    cfg = dict(SOLVER_DEFAULTS, **settings.get('solver', {}))
    mode_code = normalize_calc_mode(cfg.get('calc_mode') or 'Середній')
    mode = CALC_LABELS_UK[mode_code] if mode_code in CALC_LABELS_UK else str(cfg.get('calc_mode') or '').strip()
    mode = next((m for m in CALC_MODES if m.lower() == mode.lower()), None)
    if mode is None:
        raise ValueError(f'Режим розрахунку: допустимо {", ".join(CALC_MODES)}')
    cfg['calc_mode'] = mode
    if mode != 'Ручний':                            # v3.2.0: режим перекриває ручні значення
        cfg.update(MODE_PRESETS[mode])
    for k, (label, lo, hi) in SOLVER_LIMITS.items():
        v = cfg.get(k)
        t = str(v).strip() if v is not None else ''
        if t.casefold().endswith(('с', 's')):
            t = t[:-1].strip()
        try:
            x = float(_decimal_value(t, label))
        except ValueError as e:
            if 'неоднозначний числовий запис' in str(e):
                raise
            raise ValueError(f'{label}: введіть число секунд, наприклад {SOLVER_DEFAULTS[k]}')
        if not lo <= x <= hi:
            raise ValueError(f'{label}: допустимо від {lo} до {hi} с (введено {v})')
        cfg[k] = int(x) if x == int(x) else x
    for k, (label, lo, hi) in SOLVER_EXTRA.items():
        cfg[k] = number(cfg.get(k, SOLVER_DEFAULTS[k]), label, True, 0)
        if not lo <= cfg[k] <= hi:
            raise ValueError(f'{label}: допустимо від {lo} до {hi} (введено {cfg[k]})')
    cfg['search_enabled'] = yes_no(cfg.get('search_enabled', 'Так'), 'search_enabled', ('Так', 'Ні'))
    try:                                            # v3.6.1
        cap = float(_decimal_value(cfg.get('det_wall_cap_sec', 0) or 0, 'det_wall_cap_sec'))
    except ValueError as e:
        if 'неоднозначний числовий запис' in str(e):
            raise
        cap = -1
    if not (cap == 0 or 1 <= cap <= 86400):
        raise ValueError('settings.json → solver → det_wall_cap_sec: 0 (вимкнено) або від 1 до 86400 с')
    cfg['det_wall_cap_sec'] = cap
    try:                                            # v3.6.5
        cfg['implied_cuts'] = yes_no(cfg.get('implied_cuts', 'Так'), 'implied_cuts', ('Так', 'Ні'))
    except ValueError:
        raise ValueError('settings.json → solver → implied_cuts: дозволено лише «Так» або «Ні»')
    for k, label in SOLVER_FLAGS.items():
        try:
            cfg[k] = yes_no(cfg.get(k, SOLVER_DEFAULTS[k]), k, ('Так', 'Ні'))
        except ValueError:
            raise ValueError(f'{label}: дозволено лише «Так» або «Ні»')
    if cfg['scenario_phase_b_sec'] > cfg['scenario_time_limit_sec']:
        raise ValueError(f"{SOLVER_LIMITS['scenario_phase_b_sec'][0]}: не більше, ніж "
                         f"«{SOLVER_LIMITS['scenario_time_limit_sec'][0]}» ({cfg['scenario_time_limit_sec']} с)")
    return cfg


def missing_backends():
    """Які з точних розв’язувачів не завантажились і чому (v3.0.8)."""
    out = []
    if not cpsat_solver.available():
        out.append('OR-Tools CP-SAT: ' + (cpsat_solver.import_error() or 'не встановлено'))
    st = exact_solver.backend_status()
    for b in ('highs', 'cbc'):
        if b not in exact_solver.backends():
            out.append(f'{BACKEND_UA[b]}: ' + (st.get(b) or 'не встановлено'))
    return '; '.join(out)


def solver_chain(settings):
    """Available exact backends in order of preference: cpsat, highs, cbc."""
    cfg = solver_config(settings)
    if not cfg.get('enabled', True):
        return [], cfg
    chain = (['cpsat'] if cpsat_solver.available() else []) + exact_solver.backends()
    if cfg.get('backend', 'auto') != 'auto':
        chain = [b for b in chain if b == cfg['backend']] + [b for b in chain if b != cfg['backend']]
    return chain, cfg


def solve_group_any(comp, p, kmax, limit, mode, ht, chain, cfg, b_limit=None):
    """Backends in order; the next one is used only if the previous is NOT INSTALLED (not on a time limit)."""
    for bk in chain:
        if bk == 'cpsat':
            res = cpsat_solver.solve_group(comp, p, kmax, limit, mode, ht, cfg.get('workers', 8), b_limit=b_limit)
        else:
            res = exact_solver.solve_group(comp, p, kmax, limit, mode, [t['NumSheets'] for t in ht or []], backend=bk)
        if res['state'] != 'unavailable':
            return res, bk
    return dict(state='unknown', k=None, types=None, proven=False, dev={}), None


RELAX_OFF = {'BuyFoilCliches': 'Ні', 'BuyEmbossCliches': 'Ні', 'AllowPartialSheet': 'Ні', 'StockEnabled': 'Ні'}


def relaxed(p):
    """Увімкнено послаблення v3.0.8 (закупівля кліше, неповний аркуш, деталі на склад)."""
    return any(p.get(k) == 'Так' for k in RELAX_OFF)


def _relaxed_fallback(row, comp, q_g, ht, kmax, limit, chain, cfg, b_lim, p):
    """v3.0.8: послаблення не може дати гірший план. Модель з послабленнями більша (кліше без ліміту, склад без межі
    вгору) і за ліміт часу може не знайти розв’язку. Тоді: (1) розв’язок тієї самої групи БЕЗ послаблень — він
    допустимий і з ними; (2) повторний CP-SAT з послабленнями, стартуючи з нього (підказка) — покращення."""
    by = {x['PartName']: x for x in comp}
    ok = lambda t: t and all(validate_type(x, by, p) for x in t) and types_limit_ok(t, p)
    strict = with_overrides(q_g, RELAX_OFF)
    strict['_Norms'], strict['_ShortFoil'] = q_g.get('_Norms'), q_g.get('_ShortFoil')
    # v3.0.9: деталі, які БЕЗ послаблень неможливо розмістити («короткий» елемент фольги), у строгий розрахунок не йдуть;
    # його план (без них) — підказка для CP-SAT з послабленнями, який додає їх на ще один тип аркуша
    comp_s = [x for x in comp if not short_unplaceable(x, strict)]
    try:                                              # підказка — евристика тієї самої групи без послаблень
        hs = solve_heuristic(comp_s, strict)[0] if comp_s else []
    except Exception:
        hs = []
    _CACHE.clear()
    rs = {}
    if comp_s:
        rs, _ = solve_group_any(comp_s, strict, max(kmax, len(hs), len(ht)) + 2, limit, None, hs or ht, chain, cfg, b_lim)
    base = row['chosen']
    st_types = rs.get('types') or hs
    if len(comp_s) == len(comp):
        if ok(rs.get('types')) and plan_key(rs['types'], comp, q_g) < plan_key(base, comp, q_g):
            base = rs['types']
        hint, K2 = base, len(base)
    else:
        hint, K2 = st_types, len(st_types) + 1
    r2 = cpsat_solver.solve_group(comp, q_g, max(1, K2), limit, None, hint, cfg.get('workers', 8), b_limit=b_lim)
    if ok(r2.get('types')) and plan_key(r2['types'], comp, q_g) < plan_key(base, comp, q_g):
        base = r2['types']
    if base is not row['chosen']:
        row['chosen'] = base
        row['note'] = (row['note'] + '; ' if row['note'] else '') + \
            'CP-SAT: старт із розв’язку без послаблень (закупівля кліше / неповний аркуш / склад), далі покращення'


def tighten_types(comp, q_g, res, clique, limit, cfg, rounds=3):
    """v3.3.2: перевірка мінімуму кількості типів після CP-SAT, що не довів оптимум за ліміт часу.
    CP-SAT запускається на k − 1 типів зі стартом із поточного плану. Три результати:
      • неможливо (або оптимум із «зайвими» відхиленнями доведено) — мінімум доведено (як у v3.2.1–3.3.0);
      • знайдено допустимий план на менше типів без «зайвих» відхилень — ПРИЙМАЄТЬСЯ і перевіряється далі
        (у 3.3.0 цей план відкидався: на B2 результат лишався 5 типів, хоча перевірка вже бачила 4);
      • нічого не знайдено за ліміт — без змін.
    Не більше rounds кроків; кожен крок — лише коли попередній знайшов кращий план, тому без покращення час той самий,
    що в 3.3.0. Повертає (res, на скільки типів зменшено)."""
    by = {x['PartName']: x for x in comp}
    k0 = res['k']
    for _ in range(max(1, rounds)):
        k = res['k']
        if k <= clique:
            res = dict(res, proven=True)
            break
        chk, _bk = solve_group_any(comp, q_g, k - 1, limit, None, res['types'], ['cpsat'], cfg, 2)
        # v3.2.1: розв'язок з «зайвими» відхиленнями доводить мінімум лише якщо він ОПТИМАЛЬНИЙ (доведений);
        # обрізаний лімітом часу розв'язок нічого не доводить (давало хибну нижню межу — V28 на B2)
        if chk['state'] == 'infeasible' or (chk.get('types') and chk.get('excess') and chk.get('proven')):
            res = dict(res, proven=True)
            break
        t = chk.get('types')
        if (t and not chk.get('excess') and len(t) < k and all(validate_type(x, by, q_g) for x in t)
                and types_limit_ok(t, q_g) and plan_key(t, comp, q_g) < plan_key(res['types'], comp, q_g)):
            res = dict(res, types=t, k=len(t), proven=bool(chk.get('proven')), excess=0,
                       state='optimal' if chk.get('proven') else 'feasible', dev=chk.get('dev', {}))
            if res['proven']:
                break
            continue
        break
    return res, k0 - res['k']


def allocate_budget(opts, n_total, p):
    """v3.6.3: спільний N — вибір варіанта кожної групи (повний N / «точно в кількість») за СУМАРНОЮ ієрархією.
    opts: для кожної групи список (деталей з допуском, бюджет, рядок групи). Кожен варіант оцінюється з необмеженим
    допуском (нічого не рахується «понад N» всередині групи), а перевищення N рахується ОДИН раз для всього замовлення:
    max(0, Σ деталей з допуском − N). У 3.3.0–3.6.2 варіант «точно в кількість» вважався таким, що не витрачає N,
    навіть якщо його деталі фактично друкувались з допуском, і план міг мати «понад N» та зайвий тип.
    Точний перебір (DP за сумою деталей з допуском): у межах однієї суми порівнюються решта критеріїв лексикографічно."""
    best = {0: (None, [])}
    for o in opts:
        nxt = {}
        for used_n, (vec, pick) in best.items():
            for _c, _bud, r in o:
                k = plan_key(r['chosen'], r['comp'], with_overrides(p, {'TolPartsMax': max(1, len(r['comp']))}))
                t = used_n + k[5]                     # деталі з допуском (у межах допуску) цього варіанта
                v = tuple(k) if vec is None else tuple(a_ + b_ for a_, b_ in zip(vec, k))
                if t not in nxt or v < nxt[t][0]:
                    nxt[t] = (v, pick + [r])
        best = nxt

    def total_key(t, v):
        v = list(v)
        v[2] = max(0, t - n_total)                    # понад N — один раз на все замовлення
        v[5] = min(t, n_total)
        return tuple(v)
    return min(best.items(), key=lambda kv: total_key(kv[0], kv[1][0]))[1][1]


def compute_plan(parts, p, settings, progress=None, quick=False, warm=None):
    """Heuristic → per-group exact model (CP-SAT → HiGHS → CBC) → reserve & advisor. Returns types, info, problems.
    quick=True — scenarios: shorter limits, no advisor. warm — a known plan used as a start
    if it is valid under these parameters, so a relaxed scenario is never worse than it."""
    if '_ShortFoil' not in p:
        p['_ShortFoil'] = short_foil_table(parts, p)
    with TM.stage('2 Евристика', detail=not quick):
        h_types, baseline, repack, problems, groups, pool = solve_heuristic(parts, p, None if quick else progress)
    placed = [x for g in groups for x in g]
    chain, cfg = solver_chain(settings)
    milp = [b for b in chain if b != 'cpsat']
    p['_Det'] = cfg.get('deterministic') == 'Так'           # v3.1.0: відтворюваність
    p['_Cuts'] = cfg.get('implied_cuts') == 'Так'           # v3.6.5: вторинні обмеження моделі CP-SAT
    p['_DetCap'] = float(cfg.get('det_wall_cap_sec') or 0)   # v3.6.1: 0 = без запобіжника реального часу
    workers = int(cfg.get('workers', 8))
    use_cache = cfg.get('use_cache') == 'Так'
    use_pool = cfg.get('use_pool') == 'Так' and 'cpsat' in chain and not quick
    # v3.0.7: деталі, які евристика не розмістила (наприклад, ліміт кліше фольги), теж ідуть у точну модель —
    # вона може зібрати для них окремий тип аркуша з деталями інших типів (у межах «Максимум типів для однієї деталі»)
    names_placed = {x['PartName'] for x in placed}
    elig = [x for x in parts if x['PartName'] in names_placed or (chain and placeable(x, p))]
    comps = exact_solver.components(elig, p) if elig else []
    # v3.10.0: група з ОДНІЄЇ нерозміщеної деталі, ліміт кліше якої (фольга / конгрев) менший за позицій аркуша, а
    # неповний аркуш заборонено, — доведено нерозміщувана (сумісних партнерів немає). Причина вже на «Проблемах»;
    # окрема група з 0 типів у «Резерві типів» не створюється.
    comps = [c for c in comps if not (len(c) == 1 and c[0]['PartName'] not in names_placed
                                      and part_cap(c[0], p) < p['PartsPerSheet'] and not partial_ok(p))]
    n_total = deviators_allowed(p)                     # спільний на все замовлення «бюджет» деталей з допуском (N)
    limit = cfg.get('scenario_time_limit_sec', 15) if quick else cfg.get('group_time_limit_sec', 30)
    b_lim = cfg.get('scenario_phase_b_sec', 4) if quick else None
    final, reserve, used = [], [], set()

    def solve_one(ci, comp, budget):
        """Одна група сумісних деталей з бюджетом N = budget (v3.3.0: винесено для глобального розподілу N)."""
        names = {x['PartName'] for x in comp}
        q_g = with_budget(p, budget)   # v3.3.0: бюджет N цієї групи
        ht = [t for t in h_types if set(t['Counts']) <= names]
        h_only = list(ht)
        start_note = ''
        cached = POOL.cache_plans_valid(comp, p) if use_cache else []
        for cp_ in cached:                                 # v3.1.0: кеш розв’язків — старт не гірший за минулий запуск
            if plan_key(cp_, comp, q_g) < plan_key(ht, comp, q_g):
                ht, start_note = cp_, 'старт із кешу розв’язків'
        if warm:
            by_c = {x['PartName']: x for x in comp}
            wt = [dict(t) for t in warm if set(t['Counts']) <= names]
            if wt and set().union(*(set(t['Counts']) for t in wt)) == names \
                    and all(validate_type(t, by_c, p) and t['NumSheets'] >= max(1, p['MinSheetsPerType']) for t in wt) \
                    and types_limit_ok(wt, p) and plan_key(wt, comp, q_g) < plan_key(ht, comp, q_g):
                ht = wt
        clique, lb_why = POOL.lower_bound(comp, p)          # v3.1.0: комбінована межа
        hk = plan_key(ht, comp, q_g)
        ht_bad = hk[0] + hk[2] > 0                        # евристика порушує допуск або N
        if quick and hk[0] == 0:
            ht_bad = False                                # варіанти: перевищення N не виправляємо додатковими типами (швидкість)
        row = dict(no=ci, comp=comp, heur=len(h_only), clique=clique, model_min=None, proven=False, chosen=ht,
                   note='', glb=clique, heur_issue=issued_total(h_only, p), heur_clean=sum(t['NumSheets'] for t in h_only),
                   struct={}, budget=max(0, budget), lb_why=lb_why, pool=0)
        if len(ht) <= clique and not ht_bad and not (not quick and hk[2]):
            row.update(model_min=len(ht), proven=True, note=f'досягнуто нижньої межі ({lb_why})')
        elif chain:
            if progress and not quick:
                progress(22 + int(25 * ci / len(comps)), f'Точна модель: група {ci}/{len(comps)} ({len(comp)} деталей)')
            kmax = len(ht) + 2 if ht_bad else len(ht) - 1   # з порушеннями — можна більше типів, щоб їх прибрати
            with TM.stage('CP-SAT: мінімум типів, потім аркуші', detail=not quick):
                res, bk = solve_group_any(comp, q_g, kmax, limit, None, ht, chain, cfg, b_lim)
            tightened = 0
            if bk == 'cpsat' and res.get('types') and not res['proven'] and res['k'] and res['k'] > clique \
                    and not res.get('excess'):
                # phase A hit the time limit: prove the minimum with a separate (usually fast) check on k − 1 types.
                # v3.3.2: якщо перевірка ЗНАЙШЛА допустимий план на менше типів — він приймається (раніше відкидався)
                with TM.stage('Перевірка мінімуму на k − 1 типів', detail=not quick):
                    res, tightened = tighten_types(comp, q_g, res, clique, limit, cfg)
            if bk:
                used.add(bk)
            glob = bk == 'cpsat'
            if res['state'] == 'infeasible' and not ht_bad:
                row.update(model_min=len(ht), proven=True,
                           note=f'{BACKEND_UA.get(bk, bk)} довів: менше {types_word(len(ht))} неможливо')
                if glob or len(ht) - 1 == 1:
                    row['glb'] = max(row['glb'], len(ht))
            elif res['state'] == 'infeasible':
                row['note'] = (f'{BACKEND_UA.get(bk, bk)}: навіть з {types_word(kmax)} неможливо дотриматися допуску — '
                               f'див. «Проблеми»')
            elif res.get('types'):
                cand = res['types']
                if not tightened:              # v3.6.7: діагностика фази B — лише для плану цього розв’язку
                    for kd in ('phase_b_objective', 'phase_b_bound', 'phase_b_gap_pct'):
                        row[kd] = res.get(kd)
                by = {x['PartName']: x for x in comp}
                if all(validate_type(t, by, p) for t in cand) and types_limit_ok(cand, p) \
                        and plan_key(cand, comp, q_g) < plan_key(ht, comp, q_g):
                    row['chosen'] = cand
                exc = res.get('excess') or 0
                if res['proven'] and res['k'] is not None and not exc:
                    row.update(model_min=res['k'], proven=True)
                    if glob:
                        row['glb'] = max(row['glb'], res['k'])
                    row['note'] = (f'{BACKEND_UA.get(bk, bk)}: мінімум доведено' +
                                   (' глобально' if glob else ' серед кандидатних тиражів'))
                elif exc:
                    row['note'] = (f'{BACKEND_UA.get(bk, bk)}: деталей з допуском на {exc} більше, ніж дозволено — '
                                   f'збільшіть «{PARAM_LABELS["TolPartsMax"]}» або дозвольте мікси')
                else:
                    row['note'] = f'{BACKEND_UA.get(bk, bk)}: ліміт часу — знайдено краще, мінімум не доведено'
                if tightened:
                    row['note'] += (f'; перевірка мінімуму знайшла план на {types_word(res["k"])} '
                                    f'(−{tightened} від першого розв’язку)')
            else:
                row['note'] = 'ліміт часу: точна модель не завершилась'
            if relaxed(p) and 'cpsat' in chain and (row['chosen'] is ht or not row['proven']):
                with TM.stage('Старт із розв’язку без послаблень', detail=not quick):
                    _relaxed_fallback(row, comp, q_g, ht, kmax, limit, chain, cfg, b_lim, p)
            if use_pool and len(comp) > 1:                 # v3.1.0: пул розкладок + головна модель вибору
                pg = [build_type(g, p)[0] for g in pool if g and {x['PartName'] for x in g} <= names]
                _CACHE.clear()
                with TM.stage('Пул розкладок: збір', detail=not quick) as st_p:
                    pats = POOL.collect(comp, q_g, [row['chosen'], ht, h_only, pg] + cached, gen_pairs=not quick)
                    st_p['count'] = len(pats)
                row['pool'] = len(pats)
                ch = row['chosen']
                kc = plan_key(ch, comp, q_g)                    # v3.6.0: один раз замість двох
                kp = len(ch) + (2 if kc[0] + kc[2] else 0)
                with TM.stage('Пул розкладок: головна модель', detail=not quick):
                    mres = POOL.master(comp, q_g, pats, kp, min(limit, 20) if not quick else min(limit, 5), workers, ch)
                cand = mres.get('types')
                byc = {x['PartName']: x for x in comp}
                if cand and all(validate_type(t, byc, p) for t in cand) and types_limit_ok(cand, p) \
                        and plan_key(cand, comp, q_g) < plan_key(ch, comp, q_g):
                    row['chosen'] = cand
                    row['note'] = (row['note'] + '; ' if row['note'] else '') + \
                        f'пул розкладок ({len(pats)}): {types_word(len(ch))} → {types_word(len(cand))}, аркушів менше'
                    used.add('cpsat')
            lns_t = float(cfg.get('lns_time_sec') or 0)
            if lns_t > 0 and 'cpsat' in chain and not quick and len(row['chosen']) >= 2:   # v3.2.0: доуточнення
                ch = row['chosen']
                pf = (lambda m, ci=ci: progress(48, f'Група {ci}: {m}')) if progress else None
                with TM.stage('Доуточнення 2–3 типів', detail=not quick) as st_l:
                    new, stl = POOL.lns(comp, q_g, ch, lns_t, workers, 3, pf)
                    st_l['count'] = stl.get('steps')
                    st_l['note'] = f"прийнято кроків: {stl.get('accepted', 0)}"
                row['lns'] = stl
                if new is not ch and plan_key(new, comp, q_g) < plan_key(ch, comp, q_g):
                    row['chosen'] = new
                    row['note'] = (row['note'] + '; ' if row['note'] else '') + (
                        f"доуточнення: {stl['steps']} кроків, прийнято {stl['accepted']}, "
                        f"{types_word(stl['before_types'])} → {types_word(stl['after_types'])}, "
                        f"аркушів з приладкою {stl['before_issue'] - stl['after_issue']:+d}".replace('+', '−', 1)
                        if stl['before_issue'] > stl['after_issue'] else
                        f"доуточнення: {stl['steps']} кроків, прийнято {stl['accepted']}")
                    used.add('cpsat')
            if not glob and clique < 2 and milp:
                r1 = exact_solver.solve_group(comp, q_g, 1, 10, None, backend=milp[0])
                if r1['state'] == 'infeasible':
                    row['glb'] = max(row['glb'], 2)
        else:
            row['note'] = 'точна модель вимкнена або розв’язувачі не встановлені'
        if start_note:
            row['note'] = (row['note'] + '; ' if row['note'] else '') + start_note
        return row

    def devs_of(row):
        q_now = printed(row['chosen'])
        return sum(1 for x in row['comp'] if is_deviation(x, q_now[x['PartName']], p))

    # v3.3.0: СПІЛЬНИЙ бюджет N на все замовлення. Крок 1: кожна група з повним N (у фазі B точна модель сама
    # мінімізує кількість деталей з допуском — критерій 4). Якщо сумарно вистачає N — це і є результат (не залежить
    # від порядку груп). Інакше крок 2: для груп, що використали допуск, рахується ще варіант «точно в кількість»
    # (бюджет 0), і точний перебір (DP) вибирає комбінацію з найкращою сумарною ієрархією (порушення → понад N → типи →
    # порожні позиції → деталі з допуском → аркуші з приладкою → розкид) при сумі ≤ N.
    def timed_one(ci, comp, budget, tag=''):
        with TM.stage(f'Група {ci} ({len(comp)} дет.){tag}', detail=not quick) as st_g:
            r_ = solve_one(ci, comp, budget)
            st_g['count'] = len(r_['chosen'])
            st_g['note'] = f"типів: {len(r_['chosen'])}; {r_['note']}"[:300]
            return r_

    st3 = TM.stage('3 Точна модель по групах', count=len(comps), detail=not quick)
    st3.__enter__()
    rows_full = [timed_one(ci, comp, n_total) for ci, comp in enumerate(comps, 1)]
    d_full = [devs_of(r) for r in rows_full]
    n_alloc_note = ''
    if sum(d_full) <= n_total:
        chosen_rows = rows_full
    else:
        opts = []
        for i, (r, d) in enumerate(zip(rows_full, d_full)):
            o = [(d, n_total, r)]
            if d > 0:
                if progress and not quick:
                    progress(47, f'Спільний N: група {r["no"]} — варіант «точно в кількість»')
                r0 = timed_one(r['no'], r['comp'], 0, ' — «точно в кількість» (спільний N)')
                o.append((devs_of(r0), 0, r0))
            opts.append(o)
        chosen_rows = allocate_budget(opts, n_total, p)
        n_alloc_note = 'спільний N розподілено між групами (не вистачало на всі)'
    dev_by = [devs_of(r) for r in chosen_rows]
    for i, row in enumerate(chosen_rows):
        row['budget'] = max(0, n_total - sum(d for j, d in enumerate(dev_by) if j != i))
        row['n_used'] = dev_by[i]
        if n_alloc_note:
            row['note'] = (row['note'] + '; ' if row['note'] else '') + f'{n_alloc_note}: група — {dev_by[i]}'
        comp = row['comp']
        if use_cache and not quick and row['chosen']:
            POOL.cache_save(comp, row['chosen'])
        final += row['chosen']
        reserve.append(row)
    types, method = h_types, 'Евристика'
    names_ = ', '.join(BACKEND_UA[b] for b in chain if b in used)
    on_final = {n for t in final for n in t['Counts']}
    cov = [x for x in elig if x['PartName'] in on_final]
    ex, rp = repack_after_dedup(dedup([dict(t) for t in final], p), cov, p)
    by = {x['PartName']: x for x in parts}
    if all(validate_type(t, by, p) for t in ex) and all(printed(ex)[x['PartName']] > 0 for x in cov) \
            and set(names_placed) <= {x['PartName'] for x in cov} \
            and types_limit_ok(ex, p) and plan_key(ex, elig, p) < plan_key(h_types, elig, p):
        types, repack = ex, rp
        now = printed(types)                       # деталі, які розмістила лише точна модель, — не «неможливо»
        problems = [r for r in problems if not (r[1] and now.get(r[1], 0) > 0 and 'неможливо розмістити' in str(r[2]))]
        method = (f'Точна модель ({names_}) по групах (евристика: {len(h_types)} → {len(ex)} типів)' if used
                  else f'Евристика + основний план (евристика: {len(h_types)} → {len(ex)} типів)')
    elif used:
        method = f'Евристика; точна модель ({names_}) кращого плану не знайшла'
    if not chain:
        method += ' (точні розв’язувачі вимкнені або не встановлені)'
    st3.__exit__(None, None, None)
    for row in reserve:
        names = {x['PartName'] for x in row['comp']}
        row['final'] = sum(1 for t in types if set(t['Counts']) & names)
        row['final_issue'] = issued_total([t for t in types if set(t['Counts']) & names], p)
        if row['final'] < row['glb']:                     # v3.2.1: запобіжник — знайдено менше типів, ніж «доведена» межа
            row['glb'] = min(row['clique'], row['final'])
            row['model_min'], row['proven'] = None, False
            row['note'] = (row['note'] + '; ' if row['note'] else '') + \
                'межу точної моделі не підтверджено (знайдено менше типів) — показано комбінаторну межу'
        row['proof'] = ('Так — глобально' if row['final'] <= row['glb'] else
                        'Так — серед кандидатних тиражів' if row['proven'] and row['model_min'] is not None
                        and row['final'] <= row['model_min'] else 'Ні')
        row['advice'] = '—'
    if not quick:
        if progress:
            progress(50, 'Резерв типів і порадник')
        st4 = TM.stage('4 Порадник «що прибере тип»', count=len(reserve))
        st4.__enter__()
        for row in reserve:
            names = {x['PartName'] for x in row['comp']}
            others = [x for x in placed if x['PartName'] not in names]
            adv = []
            if row['final'] > 1 and chain:
                q_g = with_budget(p, row['budget'])
                adv_bk = 'cpsat' if 'cpsat' in chain else (milp[0] if milp else None)   # v3.6.2: CP-SAT — основний
                txt, row['struct'] = advisor(row['comp'], q_g, cfg, row['final'], row['clique'], adv_bk)
                if row['glb'] > row['clique'] and row['final'] <= row['glb']:
                    txt = f'Без поступок менше {types_word(row["final"])} неможливо (доведено CP-SAT). ' + txt
                adv.append(txt)
            adv += switch_advice(row['comp'], others, p)
            row['advice'] = ' | '.join(a for a in adv if a) or '—'
        st4.__exit__(None, None, None)
    lb = sum(r['glb'] for r in reserve)
    info = dict(method=method, heuristic_types=len(h_types), repack=repack, lower_bound=lb, groups=len(comps),
                proven_all=all(r['final'] <= r['glb'] for r in reserve), reserve=reserve,
                backends=(' → '.join(BACKEND_UA[b] for b in chain) + ' → евристика (лише резерв)') if chain
                else 'немає (лише евристика)', backends_missing=missing_backends(), chain=chain)
    _CACHE.clear()
    return types, info, problems


def extras(parts, p, types, info, settings, progress=None):
    """v3.1.0: альтернативні розкладки (8) і «що заважає» (10) — після основного розрахунку."""
    chain, cfg = solver_chain(settings)
    alts, blocks = [], []
    if 'cpsat' not in chain:
        return alts, blocks
    workers = int(cfg.get('workers', 8))
    t_alt = cfg.get('advisor_time_limit_sec', 10)
    rows = sorted(info.get('reserve', []), key=lambda r: -len(r['comp']))
    n_alt = int(cfg.get('alt_count', 2))
    with TM.stage('7 Альтернативні розкладки'):
        for row in rows[:2]:
            names = {x['PartName'] for x in row['comp']}
            base = [t for t in types if set(t['Counts']) & names]
            if n_alt and len(base) >= 2 and plan_key(base, row['comp'], with_overrides(
                    p, {'TolPartsMax': row.get('budget', deviators_allowed(p))}))[:3] == (0, 0, 0):
                if progress:
                    progress(57, f'Альтернативні розкладки: група {row["no"]}')
                q = with_budget(p, row.get('budget', deviators_allowed(p)))
                for a in POOL.alternatives(row['comp'], q, base, n_alt, t_alt, workers, float(cfg.get('alt_tolerance_pct', 2))):
                    alts.append((row['no'], base, a))
    if cfg.get('blockers_enabled') != 'Так':
        return alts, blocks
    with TM.stage('8 Що заважає') as st8:
        left, notes = 40, []
        for row in rows:
            names = {x['PartName'] for x in row['comp']}
            k = sum(1 for t in types if set(t['Counts']) & names)
            if k <= row['glb'] or left <= 0:
                continue
            if progress:
                progress(58, f'Що заважає: група {row["no"]}')
            q = with_budget(p, row.get('budget', deviators_allowed(p)))
            res, stat = POOL.blockers_ex(row['comp'], q, k, float(cfg.get('blockers_time_limit_sec', 10)), workers,
                                         max_checks=left)
            left -= stat['solves']                       # v3.6.4: бюджет — у розрахунках CP-SAT, а не в деталях
            blocks += [(row['no'], k, x, a, b) for x, a, b in res]
            notes.append(f"група {row['no']}: {stat['method']}, розрахунків {stat['solves']}"
                         + (f", у ядрі {stat['core']}" if stat.get('core') is not None else ''))
        st8['note'] = '; '.join(notes)
    return alts, blocks


def blocking_table(reserve, p):
    """Пари груп: яке правило не дає поставити деталі на один аркуш і чи може це зняти перемикач."""
    rows = []
    comps = [r['comp'] for r in reserve]
    for a in range(len(comps)):
        for b in range(a + 1, len(comps)):
            cnt, sw_only, total, sw = Counter(), True, 0, set()
            for x in comps[a]:
                for y in comps[b]:
                    rs = incompat_reasons(x, y, p)
                    total += 1
                    for code, txt in rs:
                        cnt[txt] += 1
                        if code in SWITCH_KEYS:
                            sw.add(SWITCH_LABEL[code])
                    if any(code not in SWITCH_KEYS for code, _ in rs):
                        sw_only = False
            sw = sorted(sw)
            if sw_only and sw:
                concl = 'Знімається перемикачем: ' + ', '.join(sw)
            elif sw:
                concl = 'Частково перемикачем; решту пар блокують фарби / лаки (незмінні правила)'
            else:
                concl = 'Незмінні правила (фарби / лаки) — перемикачі не допоможуть'
            rows.append([reserve[a]['no'], reserve[b]['no'], ', '.join(f"#{x['No']:02d}" for x in comps[a]),
                         ', '.join(f"#{x['No']:02d}" for x in comps[b]), total,
                         '; '.join(f'{v}: {k}' for k, v in cnt.most_common()), ', '.join(sw) or '—', concl])
    return rows


def price_table(reserve, p, types, settings, progress=None):
    """v3.1.0 «Ціна типів» = межа Парето по кількості типів: для кожного K — мінімум ЧИСТИХ аркушів (CP-SAT по групах,
    комбінування груп), надтираж цієї комбінації і позначка Парето (не гірше за типами, аркушами і надтиражем)."""
    chain, cfg = solver_chain(settings)
    if 'cpsat' not in chain or not cfg.get('price_table', True):
        return []
    p = dict(p, _Det=cfg.get('deterministic') == 'Так')
    curves = []
    for row in reserve:
        names = {x['PartName'] for x in row['comp']}
        grp = [t for t in types if set(t['Counts']) & names]
        over = lambda ts: sum(max(0, printed(ts)[x['PartName']] - x['RequiredQty']) for x in row['comp'])
        cur = len(grp)
        f = {cur: (sum(t['NumSheets'] for t in grp), over(grp))}
        stt = {cur: 'основний'}                       # v3.3.0: чесний статус кожної точки
        top = min(max(cur, row['heur']) + 2, len(row['comp']))
        for K in range(row['glb'], top + 1):
            if K == cur:
                continue
            if progress:
                progress(56, f'Ціна типів: група {row["no"]}, {types_word(K)}')
            q_g = with_budget(p, row.get('budget', deviators_allowed(p)))
            res = cpsat_solver.solve_group(row['comp'], q_g, K, cfg.get('price_time_limit_sec', 10), None,
                                           None, cfg.get('workers', 8), exact_k=True)
            if res['types']:
                v = (sum(t['NumSheets'] for t in res['types']), over(res['types']))
                if K not in f or v < f[K]:
                    f[K] = v
                    stt[K] = 'доведено' if res.get('phase_b_optimal') else 'знайдено за ліміт'
            elif res.get('state') == 'infeasible':
                stt.setdefault(-K, 'неможливо (доведено)')
        curves.append((row['no'], f, stt))
    best = {0: (0, 0, [])}
    stt_of = {}
    for no, f, stt in curves:
        for K in f:
            stt_of[(no, K)] = stt.get(K, 'знайдено за ліміт')
        nxt = {}
        for T, (iss, ov, comp) in best.items():
            for K, (v, o) in f.items():
                cand = (iss + v, ov + o, comp + [(no, K)])
                if T + K not in nxt or cand[:2] < nxt[T + K][:2]:
                    nxt[T + K] = cand
        best = nxt
    main_T, main_issue = len(types), sum(t['NumSheets'] for t in types)
    pts = {T: (iss, ov) for T, (iss, ov, _) in best.items()}
    pareto = {T for T, (a, o) in pts.items()
              if not any((T2 <= T and a2 <= a and o2 <= o) and (T2, a2, o2) != (T, a, o) for T2, (a2, o2) in pts.items())}
    rows = []
    for T in sorted(best):
        iss, ov, comp = best[T]
        d = iss - main_issue
        per = '' if T >= main_T else round(d / (main_T - T), 1)
        note = 'основний результат' if T == main_T else ('менше типів — більше аркушів' if T < main_T else 'більше типів')
        sts = [stt_of.get((no, k), 'знайдено за ліміт') for no, k in comp if k]
        status = ('основний результат' if T == main_T else
                  'мінімум аркушів доведено' if all(x in ('доведено', 'основний') for x in sts) else
                  'найкраще знайдене за ліміт часу (не доведено)')
        rows.append([T, iss, ov, d, per, '; '.join(f'гр.{no}: {k}' for no, k in comp if k),
                     'так' if T in pareto else 'ні', note, status])
    lb = sum(r['glb'] for r in reserve)
    if rows and rows[0][0] == lb:
        tail = (f'Менше {types_word(lb)} неможливо за поточних правил і допусків (доведено). '
                'Скоротити далі можна лише поступками — див. «Варіанти розрахунку», «Що заважає» і порадник у «Резерві типів».')
        rows.append(['—', '—', '—', '—', '—', '—', '—', tail, 'доведено'])
    return rows

# ---------------- scenarios ----------------

def _summary(t, parts, q):
    qty = printed(t)
    cl = classify(t, parts, q)
    v = sum(1 for x in parts if cl[x['PartName']] == 'hard')
    good = sum(x['NumSheets'] for x in t)
    mr = sum(makeready(x['ColorCount'], x['NumSheets'], q)[0] for x in t)
    return dict(types=len(t), good=good, mr=mr, issue=good + mr,
                over=sum(max(0, qty[x['PartName']] - x['RequiredQty']) for x in parts),
                under=sum(max(0, x['RequiredQty'] - qty[x['PartName']]) for x in parts), viol=v)


def _row(i, name, ov, method, s, main, expected=''):
    def d(k):
        x = s[k] - main[k]
        return f'{x:+d}' if x else '0'
    diff = f"типів {d('types')}, видати аркушів {d('issue')}, надтираж {d('over')} шт"
    return [i, name, json.dumps(ov, ensure_ascii=False) if ov else '—', method, s['types'], s['good'], s['mr'], s['issue'],
            s['over'], s['under'], s['viol'], 'OK' if s['viol'] == 0 else 'Є порушення', diff, expected, '']


def _conclusion(r, main):
    if r[10]:
        return 'є порушення допуску — без поступок не застосовувати'
    dt, di = r[4] - main['types'], r[7] - main['issue']
    if dt < 0 and di <= 0:
        return 'краще за всіма показниками'
    if dt < 0:
        return f'−{-dt} тип. за +{di} аркушів ({di / -dt:.0f} аркушів на тип)'
    if dt == 0 and di < 0:
        return f'та сама кількість типів, −{-di} аркушів'
    if dt == 0 and di == 0:
        return 'без змін'
    if dt == 0:
        return f'та сама кількість типів, +{di} аркушів — гірше'
    if di < 0:
        return f'+{dt} тип. за −{-di} аркушів'
    return 'гірше за всіма показниками'


def scenario_list(p):
    out = [(f'{SWITCH_LABEL[k]} — протилежне', {k: NO if p[k] == YES else YES}, 'switch') for k in MIX_KEYS]
    out += [(f'Конгрев на аркуші: {m}', {'EmbossMode': m}, 'switch') for m in EMB_MODES]
    # per-flow rule: the pairwise compatibility does not change, so it is always recalculated
    out += [(f'{SWITCH_LABEL["FoilClicheMix"]}: {m}', {'FoilClicheMix': m}, '') for m in FC_MODES]
    out += [(f'Debossing на аркуші: {m}', {'DebossMode': m}, 'switch') for m in DEB_MODES]
    out += [('Усі мікси дозволені', dict({k: YES for k in MIX_KEYS}, EmbossMode=EMB_ANY, DebossMode=DEB_MIX,
                                          FoilClicheMix=FC_ANY), ''),
            ('Усі мікси заборонені', dict({k: NO for k in MIX_KEYS}, EmbossMode=EMB_SAME, DebossMode=DEB_SAME,
                                           FoilClicheMix=FC_ONE), '')]
    out += [(f'Допуск угору {v} %', {'TolerancePlusPct': v}, '') for v in (5, 10, 15, 20, 25)]
    out += [(f'Допуск униз {v} %', {'ToleranceMinusPct': v}, '') for v in (0, 3, 5)]
    out += [(f'Мінімум аркушів одного типу {v}', {'MinSheetsPerType': v}, '') for v in (50, 100, 200)]
    out += [('Без норм приладки', {'UseMakereadyNorms': 'Ні'}, ''), ('З нормами приладки', {'UseMakereadyNorms': 'Так'}, '')]
    out += [(f'Допуск для {n} деталей', {'TolPartsMax': n}, '') for n in (0, 1, 3, 5, 10, 300)]
    # v3.0.6: на скількох типах аркушів може стояти одна деталь (0 = без обмеження)
    out += [(f'Деталь не більше ніж на {n} типах аркушів' if n else 'Деталь на будь-якій кількості типів аркушів',
             {'MaxTypesPerPart': n}, '') for n in (1, 2, 3, 0)]
    # v3.0.8: кліше фольги, неповний залишковий аркуш, деталі на склад
    out += [(f'{PARAM_LABELS[k]}: {"Ні" if p[k] == "Так" else "Так"}', {k: 'Ні' if p[k] == 'Так' else 'Так'}, '')
            for k in YN_KEYS if (k != 'StockEnabled' or p.get('StockParts'))
            and (k != 'BuyEmbossCliches' or p.get('_HasEmbMax'))]          # v3.10.0: лише якщо є ліміт кліше конгреву
    out += [('Мікс CMYK і Pantone дозволено + допуск угору 20 %', {'CMYKPantoneMix': YES, 'TolerancePlusPct': 20}, ''),
            ('Мікс CMYK і Pantone дозволено + допуск для 10 деталей', {'CMYKPantoneMix': YES, 'TolPartsMax': 10}, '')]
    return out


def run_scenarios(parts, p, main_types, info, settings, progress=None):
    """Варіанти розрахунку — engine/variants.py (v3.0.5). Залишено для сумісності."""
    from engine import variants
    return variants.run(parts, p, main_types, info, settings, progress)


# ---------------- main entry ----------------

def _available_locale_or_default(raw, log=None):
    """v3.9.3: мовний пакет, якого немає (напр. видалений ru у старому user_settings.json), не валить розрахунок —
    береться uk, причина пишеться в журнал."""
    code = str(raw or 'uk').strip().lower()
    try:
        from engine.i18n_keys import canonical_locale, _catalog_path
        _catalog_path(canonical_locale(code))
        return code
    except (FileNotFoundError, ValueError):
        if log is not None:
            log.warning('Мовного пакета «%s» немає — використано uk', raw)
        return 'uk'


def run_processing(input_file: str, norms_file: str, output_dir: str, settings: dict) -> str:
    from engine import selfcheck, pdf_export
    t0 = time.time()
    root = project_root()
    (root / 'logs').mkdir(parents=True, exist_ok=True)
    rid = re.sub(r'[^0-9a-f]', '', str(settings.get('_run_id') or ''))[:12] or uuid.uuid4().hex[:6]   # v3.3.0
    stamp = datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S') + '_' + rid
    log = logging.getLogger('PrintPlan.' + stamp)
    log.setLevel(logging.INFO)
    log.propagate = False
    h = logging.FileHandler(root / 'logs' / f'run_{stamp}.log', encoding='utf-8')
    log.addHandler(h)
    timer = TM.activate(TM.Timer(log.info))           # v3.6.0: заміри часу етапів (на розрахунок не впливають)
    progress = settings.get('_progress')
    settings = json.loads(json.dumps({k: v for k, v in settings.items() if k not in ('_progress', '_run_id')}))
    locale = _available_locale_or_default(settings.get('locale'), log)
    settings['locale'] = locale
    if not str(output_dir or '').strip():        # Path('') = поточна папка процесу, а не output
        raise ValueError('Не вибрано папку результату')
    out = Path(output_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    final = out / f'PrintPlan_{stamp}.xlsx'
    # v3.3.0: усі файли запуску спершу пишуться в окрему тимчасову папку; у output публікуються лише ПІСЛЯ
    # самоперевірки, разом. Скасований / аварійний запуск не залишає в output недороблених файлів.
    stage = out / f'.pps_staging_{stamp}'
    stage.mkdir(parents=True, exist_ok=True)
    result = stage / final.name
    try:
        src = Path(input_file).resolve()
        if not src.is_file():
            raise ValueError(f'Вхідний файл не знайдено: {src.name}')
        in_hash = hashlib.sha256(src.read_bytes()).hexdigest()
        log.info('Input=%s sha256=%s', src, in_hash)
        if progress:
            progress(3, 'Читання та перевірка даних')
        solver_cfg = solver_config(settings)          # validate the time limits before any work
        with TM.stage('1 Читання входу і норм'):
            parts, p, issues = read_input(src, settings)
            want = p['UseMakereadyNorms'] == 'Так' or settings.get('scenarios', True)
            p['_Norms'] = read_norms(norms_file) if want and norms_file else None
        if p['UseMakereadyNorms'] == 'Так' and not p['_Norms']:
            raise ValueError('Увімкнено норми приладки, але файл норм не вибрано')
        types, info, problems = compute_plan(parts, p, settings, progress)
        if 'cpsat' not in info['chain'] and solver_config(settings).get('enabled', True):
            issues.append(['', '', 'OR-Tools CP-SAT недоступний — працюють лише запасні розв’язувачі (результат може мати '
                           'більше типів / порушень, деталь з малою кількістю кліше може не отримати окремий аркуш)',
                           'Python: 01_install_dependencies.bat; EXE: перезберіть 03_build_portable_exe.bat '
                           '(збірка перевіряє CP-SAT і зупиняється, якщо його немає)'])
        base_types = [dict(t) for t in types]
        with TM.stage('5 Блокування груп'):
            info['blocking'] = blocking_table(info['reserve'], p)
        if progress:
            progress(55, 'Ціна типів (типи ↔ аркуші)')
        with TM.stage('6 Ціна типів', count=len(info['reserve'])):
            info['price'] = price_table(info['reserve'], p, base_types, settings, progress)
        info['alternatives'], info['blockers'] = extras(parts, p, base_types, info, settings, progress)
        info['alt_requested'] = bool(solver_cfg.get('alt_count')) and 'cpsat' in info['chain']
        info['alt_note'] = (f"з тією самою кількістю типів, без порушень і з аркушами не більше ніж "
                            f"+{solver_cfg.get('alt_tolerance_pct')} % — не знайдено за ліміт порадника; групи з порушеннями "
                            f"допуску або неповним аркушем не розглядаються")
        scen = None
        if settings.get('scenarios', True):
            with TM.stage('9 Варіанти розрахунку') as st9:
                scen = run_scenarios(parts, p, base_types, info, settings, progress)
                st9['count'] = len(scen['rows'])
                st9['note'] = (f"процесів: {scen.get('processes')}; перераховано сценаріїв: {scen.get('computed')}; "
                               f"однакових за параметрами (результат узято з першого): {scen.get('reused', 0)}")
        info['input_hash'] = in_hash
        info['solver_cfg'] = solver_cfg
        info['versions'] = library_versions()
        info['elapsed'] = round(time.time() - t0, 1)
        from engine.i18n_keys import is_source_locale as _is_src
        localized_out = not _is_src(locale)
        # v3.8.1: самоперевірка завжди перевіряє канонічну (українську) копію результату; для іншої мови
        # та сама розкладка будується вдруге з підписами мови запуску (розрахунок не повторюється).
        snapshot = copy.deepcopy((problems, issues)) if localized_out else None
        check_locale = 'uk' if localized_out else locale
        with TM.stage('10 Excel-результат'):
            wb, status, good, mrs = build_workbook(parts, p, base_types, info, problems, issues, scen,
                                                   locale=check_locale)
            items = rules(p, settings, locale=locale)
            add_rules_sheet(wb, rules(p, settings, locale=check_locale) if localized_out else items,
                            locale=check_locale)
            add_i18n_metadata(wb, check_locale)
            tmp = result.with_suffix('.tmp.xlsx')
            wb.save(tmp)
            wb.close()
            os.replace(tmp, result)
        pdf = None
        if settings.get('export_pdf', True):
            with TM.stage('11 PDF схем', count=len(base_types)):
                try:
                    pdf = pdf_export.export(base_types, {x['PartName']: x for x in parts}, p,
                                            result.with_suffix('.schemes.pdf'), locale=locale)
                except Exception:      # PDF is optional; never break the main result
                    log.exception('PDF export failed')
                    pdf = None
        if progress:
            progress(94, 'Самоперевірка результату')
        from engine import variants as _v
        with TM.stage('12 Самоперевірка V01–V54'):
            sc = selfcheck.run(str(result), str(src), norms_file if p['_Norms'] else None, p, settings,
                               input_hash=in_hash, pdf=str(pdf) if pdf else None,
                               variants_json=_v.to_json(scen) if scen else None)
        if localized_out:
            wb_loc, _, _, _ = build_workbook(parts, p, [dict(t) for t in base_types], info, snapshot[0],
                                             snapshot[1], scen, locale=locale)
            add_rules_sheet(wb_loc, items, locale=locale)
            add_i18n_metadata(wb_loc, locale)
            tmp = result.with_suffix('.tmp.xlsx')
            wb_loc.save(tmp)
            wb_loc.close()
            os.replace(tmp, result)
        selfcheck.attach(str(result), sc, timing=timer.table())       # v3.6.0: + лист «Час етапів»
        localize_result_workbook(result, locale, customer_values=customer_values(parts))
        result.with_suffix('.rules.json').write_text(
            json.dumps(rules_json(items, locale), ensure_ascii=False, indent=2), encoding='utf-8')
        result.with_suffix('.rules.md').write_text(rule_text(items, locale=locale), encoding='utf-8')
        from engine import variants
        vjson = variants.to_json(scen, locale=locale) if scen else []
        result.with_suffix('.variants.json').write_text(json.dumps(vjson, ensure_ascii=False, indent=2), encoding='utf-8')
        summary = dict(status=status, selfcheck_errors=[c[0] for c in sc if c[2] != 'OK'], selfcheck_total=len(sc),
                       types=len(base_types), issue=good + mrs, good=good, violations=len(problems),
                       proven=bool(len(base_types) == info['lower_bound'] and info['proven_all']),
                       method=info['method'], lower_bound=info['lower_bound'],
                       top_variants=variants.top(vjson), pdf=str(final.with_suffix('.schemes.pdf')) if pdf else None,
                       elapsed=round(time.time() - t0, 1),
                       timing_top=[list(x) for x in timer.top(3)],            # v3.6.0
                       solver_calls=timer.total['solver_calls'], solver_limit_hit=timer.total['limit_hit'],
                       solver_wall_cap=timer.total['wall_cap'], milp_calls=timer.total['milp_calls'])
        summary['locale'] = locale
        summary['display'] = summary_json_display(
            locale, status, info['method'], summary['timing_top'], summary['top_variants'])
        result.with_suffix('.timing.json').write_text(json.dumps(timer.to_json(), ensure_ascii=False, indent=2),
                                                      encoding='utf-8')
        result.with_suffix('.summary.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8')
        publish(stage, out)                               # v3.3.0: публікація повного комплекту після самоперевірки
        log.info('Parts=%s types=%s good=%s makeready=%s status=%s selfcheck=%s', len(parts), len(base_types), good, mrs,
                 status, summary['selfcheck_errors'] or 'OK')
        if progress:
            sc_txt = 'OK' if not summary['selfcheck_errors'] else 'ПОМИЛКА ' + ', '.join(summary['selfcheck_errors'])
            progress(100, f'Готово: {len(base_types)} типів, чистих {good} аркушів, статус: {status}, самоперевірка: {sc_txt}')
        return str(final)
    except Exception as e:
        log.exception('Processing failed')
        _rm_stage(stage)
        result = final
        wb = Workbook()
        wb.remove(wb.active)
        sheets_map, _ = i18n_maps(locale)
        emergency_text = lambda value: translate_text(locale, ('excel_text', 'ui_text'), value)
        check_sheet = sheets_map['check']
        metric, value = emergency_text('Показник'), emergency_text('Значення')
        add_sheet(wb, check_sheet, [metric, value],
                  [[emergency_text('Версія програми'), VERSION],
                   [emergency_text('Статус'), emergency_text('ПОМИЛКА')],
                   [emergency_text('Повідомлення'), emergency_text(str(e))]],
                  {value: 90})
        add_i18n_metadata(wb, locale)
        wb.save(result)
        wb.close()
        raise ProcessingError(str(e), str(result)) from e
    finally:
        TM.activate(None)
        log.removeHandler(h)
        h.close()


def library_versions():
    """v3.3.0: версії розв’язувачів — різні версії можуть дати різний результат навіть у відтворюваному режимі."""
    from importlib import metadata
    out = []
    for name in ('ortools', 'pulp', 'highspy', 'openpyxl'):
        try:
            out.append(f'{name} {metadata.version(name)}')
        except Exception:
            out.append(f'{name} —')
    return ', '.join(out)


def _rm_stage(stage):
    import shutil
    try:
        if stage.exists() and stage.name.startswith('.pps_staging_'):
            shutil.rmtree(stage, ignore_errors=True)
    except OSError:
        pass


def publish(stage, out):
    """Переносить усі файли запуску з тимчасової папки в output (той самий диск — атомарне перейменування)."""
    for f in sorted(stage.iterdir()):
        os.replace(f, out / f.name)
    _rm_stage(stage)


def main():
    import argparse
    ap = argparse.ArgumentParser(description='Print Plan Solver engine')
    ap.add_argument('input')
    ap.add_argument('--norms', default=str(project_root() / 'templates' / 'makeready_norms.xlsx'))
    ap.add_argument('--output', default=str(project_root() / 'output'))
    ap.add_argument('--settings', default=str(project_root() / 'settings.json'))
    a = ap.parse_args()
    s = json.loads(Path(a.settings).read_text(encoding='utf-8'))
    try:
        print(run_processing(a.input, a.norms, a.output, s))
        return 0
    except ProcessingError as e:
        print(f'ERROR: {e}; звіт: {e.result_path}', file=sys.stderr)
        return 2


if __name__ == '__main__':
    raise SystemExit(main())

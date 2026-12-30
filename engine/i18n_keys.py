"""Language-independent internal codes for settings and layout rules.

Phase 1 of i18n: business logic must use codes, not UI text.
"""

import copy
import json
import logging
import time
import regex as uregex
import string
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path
from babel import Locale
from babel.core import UnknownLocaleError


_LOCALE_RE = uregex.compile(r"^[A-Za-z]{2,3}(?:[-_][A-Za-z0-9]{2,8})*$")
_RULE_TEXT_FIELDS = {
    "header": {"label", "sheet", "columns", "description"},
    "active_settings": {"settings"},
    "setting": {"label", "value"},
}
_REQUIRED_CATALOG_MAPS = (
    "sheets", "columns", "parameter_values", "rules", "schema_abbreviations",
    "timing_stages", "foil_material_labels", "input_keywords", "plural_forms",
    "glossary", "rule_text", "pdf_fonts",
)


def _project_root():
    if getattr(sys, "frozen", False):
        executable = Path(sys.executable).resolve()
        if executable.stem in {"PrintPlanSolver", "PrintPlanSolver_DEBUG"}:
            return executable.parent
    return Path(__file__).resolve().parents[1]


def canonical_locale(locale):
    value = "uk" if locale is None else str(locale).strip()
    value = value.replace("_", "-")
    if not value or not _LOCALE_RE.fullmatch(value):
        raise ValueError(f"Invalid locale code: {locale!r}")
    parts = value.split("-")
    return "-".join(
        part.lower() if index == 0 else
        part.title() if len(part) == 4 and part.isalpha() else
        part.upper() if len(part) == 2 and part.isalpha() else
        part.lower()
        for index, part in enumerate(parts)
    )


def _format_fields(template):
    fields = set()
    try:
        for _, field, _, _ in string.Formatter().parse(template):
            if field is not None:
                fields.add(field)
    except ValueError as exc:
        raise ValueError(f"Invalid format template: {template!r}") from exc
    return fields


def validate_locale_catalog(catalog, locale=None, catalog_path=None, inherited=False):
    """Validate package completeness and runtime metadata before enabling a locale."""
    if not isinstance(catalog, dict):
        raise ValueError("Locale catalog must be a JSON object")
    catalog_locale = catalog.get("locale")
    if not isinstance(catalog_locale, str) or not catalog_locale.strip():
        raise ValueError("Locale catalog has no locale code")
    code = canonical_locale(catalog_locale if locale is None else locale)
    if canonical_locale(catalog_locale) != code:
        raise ValueError(f"Locale catalog mismatch: expected {code}, got "
                         f"{(catalog or {}).get('locale')}")
    if not isinstance(catalog.get("name"), str) or not catalog["name"].strip():
        raise ValueError(f"Locale {code!r} has no display name")
    role = catalog.get("catalog_role")
    if role not in {"source", "reference"}:
        raise ValueError(f"Locale {code!r} has invalid catalog_role {role!r}")

    for section in _REQUIRED_CATALOG_MAPS:
        mapping = catalog.get(section)
        if not isinstance(mapping, dict) or not mapping:
            raise ValueError(f"Locale {code!r} is missing required section {section!r}")

    for section in ("sheets", "columns", "parameter_values", "rules",
                    "schema_abbreviations", "timing_stages", "foil_material_labels",
                    "glossary"):
        mapping = catalog[section]
        if any(not isinstance(key, str) or not key or not isinstance(value, str) or not value.strip()
               for key, value in mapping.items()):
            raise ValueError(f"Locale {code!r} contains empty or invalid {section!r} entries")
    if any(not isinstance(key, str) or not key or not isinstance(values, list)
           or not values or any(not isinstance(value, str) or not value.strip() for value in values)
           for key, values in catalog["input_keywords"].items()):
        raise ValueError(f"Locale {code!r} contains invalid input_keywords")

    try:
        expected_categories = set(Locale.parse(code.replace("-", "_")).plural_form.tags) | {"other"}
    except (UnknownLocaleError, ValueError) as exc:
        raise ValueError(f"Locale {code!r} has no CLDR data in Babel") from exc
    plural_forms = catalog["plural_forms"]
    if any(not isinstance(key, str) or not isinstance(forms, dict)
           or set(forms) != expected_categories
           or any(not isinstance(template, str) or not template.strip()
                  or _format_fields(template) != {"count"}
                  for template in forms.values())
           for key, forms in plural_forms.items()):
        raise ValueError(f"Locale {code!r} plural forms must match CLDR categories "
                         f"{sorted(expected_categories)}")

    rule_text = catalog["rule_text"]
    if set(rule_text) != set(_RULE_TEXT_FIELDS) | {"setting_separator"}:
        raise ValueError(f"Locale {code!r} has incomplete rule_text templates")
    if any(not isinstance(rule_text.get(key), str)
           or _format_fields(rule_text[key]) != fields
           for key, fields in _RULE_TEXT_FIELDS.items()):
        raise ValueError(f"Locale {code!r} has invalid rule_text placeholders")
    if not isinstance(rule_text.get("setting_separator"), str):
        raise ValueError(f"Locale {code!r} has invalid rule_text setting_separator")

    fonts = catalog["pdf_fonts"]
    if set(fonts) != {"regular", "bold"} or any(
        not isinstance(font, str) or Path(font).name != font or Path(font).suffix.lower() != ".ttf"
        for font in fonts.values()
    ):
        raise ValueError(f"Locale {code!r} has invalid PDF font metadata")
    font_root = _project_root() / "templates" / "fonts"
    for font in fonts.values():
        if not (font_root / font).is_file():
            raise ValueError(f"Locale {code!r} requires missing PDF font {font!r}")

    shaping_font = catalog.get("pdf_shaping_font")             # v3.9.6: OpenType-шрифт для HarfBuzz-шейпінгу в PDF
    if shaping_font is not None and (
            not isinstance(shaping_font, str) or Path(shaping_font).name != shaping_font
            or Path(shaping_font).suffix.lower() not in (".otf", ".ttf") or not (font_root / shaping_font).is_file()):
        raise ValueError(f"Locale {code!r} has invalid pdf_shaping_font")

    fallback_fonts = catalog.get("pdf_fallback_fonts", [])   # v3.8.1: optional glyph fallback chain
    if not isinstance(fallback_fonts, list) or any(
        not isinstance(item, dict) or not item.get("regular")
        or any(not isinstance(font, str) or Path(font).name != font
               or Path(font).suffix.lower() != ".ttf" or not (font_root / font).is_file()
               for font in item.values())
        for item in fallback_fonts
    ):
        raise ValueError(f"Locale {code!r} has invalid pdf_fallback_fonts")
    if "common_text" in catalog and (not isinstance(catalog["common_text"], dict) or any(
            not isinstance(k, str) or not isinstance(v, str) for k, v in catalog["common_text"].items())):
        raise ValueError(f"Locale {code!r} has invalid 'common_text'")
    for section in [k for k in catalog if k.endswith("_patterns")]:
        items = catalog[section]
        if not isinstance(items, list) or any(
                not isinstance(item, list) or len(item) != 2
                or not all(isinstance(x, str) for x in item)
                or _format_fields(item[0]) != _format_fields(item[1])
                for item in items):
            raise ValueError(f"Locale {code!r} has invalid {section!r}: placeholders must match")

    if role == "reference":
        if code not in {"uk", "en", "de"} and not inherited and _likely_script(code) not in {"Latn", None}:
            ui_map = catalog.get("ui_text")
            if not isinstance(ui_map, dict):
                raise ValueError(f"Locale {code!r} is missing ui_text")
            inherited_english = [
                source for source, value in ui_map.items()
                if isinstance(source, str)
                and any("\u0400" <= ch <= "\u04ff" for ch in source)
                and isinstance(value, str)
                and value.strip()
                and value.isascii()
            ]
            if inherited_english:
                raise ValueError(
                    f"Locale {code!r} contains untranslated English UI values: "
                    f"{inherited_english[:5]}"
                )
        if not isinstance(catalog.get("rule_descriptions"), dict):
            raise ValueError(f"Locale {code!r} is missing rule_descriptions")
        source_catalog = _source_catalog()
        for section in _REQUIRED_CATALOG_MAPS:
            if section == "pdf_fonts":
                continue
            source = source_catalog.get(section)
            if isinstance(source, dict) and set(catalog[section]) != set(source):
                raise ValueError(f"Locale {code!r} has incomplete {section!r} keys")
        source_rules = source_catalog["rules"]
        if set(catalog["rule_descriptions"]) != set(source_rules):
            raise ValueError(f"Locale {code!r} has incomplete rule_descriptions keys")
        if any(not isinstance(text, str) or not text.strip()
               for text in catalog["rule_descriptions"].values()):
            raise ValueError(f"Locale {code!r} has empty rule descriptions")

    if catalog_path is not None:
        path = Path(catalog_path)
        if canonical_locale(path.stem) != code:
            raise ValueError(f"Catalog filename {path.name!r} does not match locale {code!r}")
    return catalog


def _likely_script(code):
    """v3.8.1: ISO 15924 script of a locale (CLDR likely subtags): zh → Hans, pl → Latn.
    The "untranslated English value" check applies only to non-Latin scripts —
    for Latin-script languages ASCII values are legitimate translations."""
    try:
        from babel.core import get_global
        likely = get_global("likely_subtags").get(code.split("-")[0].lower())
        parts = str(likely or "").split("_")
        return next((p for p in parts[1:] if len(p) == 4 and p.isalpha()), None)
    except Exception:
        return None


def _source_catalog():
    path = _project_root() / "locales" / "uk.json"
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


def _merge_catalog(parent, own):
    """v3.9.0: власний пакет мови поверх пакета-джерела (``fallback``): словники — по ключах,
    шаблони ``*_patterns`` — власні першими, решта — з джерела."""
    merged = copy.deepcopy(parent)
    for key, value in own.items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key].update(value)
        elif isinstance(value, list) and key.endswith("_patterns") and isinstance(merged.get(key), list):
            seen = {item[0] for item in value if isinstance(item, list) and item}
            merged[key] = list(value) + [item for item in merged[key]
                                         if not (isinstance(item, list) and item and item[0] in seen)]
        else:
            merged[key] = value
    return merged


def _catalog_path(code):
    root = _project_root() / "locales"
    path = root / f"{code}.json"
    if not path.is_file() and "-" in code:
        path = root / f"{code.split('-', 1)[0]}.json"
    if not path.is_file():
        raise FileNotFoundError(f"Missing locale catalog: {path}")
    return path


def _file_stamp(path):
    stat = path.stat()
    return (str(path), stat.st_mtime_ns, stat.st_size)


def load_locale_catalog(locale="uk", _depth=0):
    """Пакет мови (з урахуванням ``fallback``: неперекладені тексти беруться з пакета-джерела).

    Результат кешується; зміна будь-якого файла ланцюжка (за mtime/розміром) перечитує пакет."""
    code = canonical_locale(locale)
    now = time.monotonic()
    memo = _CATALOG_MEMO.get(code)
    if memo is not None and now - memo[0] < 2.0:
        return memo[1]
    if _depth > 4:
        raise ValueError(f"Locale fallback chain is too deep or cyclic: {code!r}")
    path = _catalog_path(code)
    stamp = _file_stamp(path)
    cached = _CATALOG_CACHE.get(stamp)
    if cached is not None:
        catalog, deps = cached
        if all(_file_stamp(Path(dep[0])) == dep for dep in deps):
            _CATALOG_MEMO[code] = (now, catalog)
            return catalog
    with path.open("r", encoding="utf-8") as handle:
        own = json.load(handle)
    deps = [stamp]
    fallback = own.get("fallback")
    if fallback:
        parent = load_locale_catalog(fallback, _depth + 1)
        deps += [_file_stamp(_catalog_path(canonical_locale(c))) for c in _fallback_chain(fallback)]
        catalog = _merge_catalog(parent, own)
        catalog = validate_locale_catalog(catalog, catalog_path=path, inherited=True)
    else:
        catalog = validate_locale_catalog(own, catalog_path=path)
    _CATALOG_CACHE[stamp] = (catalog, deps)
    _CATALOG_MEMO[code] = (now, catalog)
    return catalog


def _fallback_chain(code, _depth=0):
    out = [code]
    if _depth > 4:
        return out
    try:
        with _catalog_path(canonical_locale(code)).open("r", encoding="utf-8") as handle:
            nxt = json.load(handle).get("fallback")
    except (OSError, ValueError):
        return out
    return out + (_fallback_chain(nxt, _depth + 1) if nxt else [])


def is_rtl(locale):
    """Писемність справа наліво (CLDR character order)."""
    try:
        return Locale.parse(canonical_locale(locale).replace("-", "_")).character_order == "right-to-left"
    except (UnknownLocaleError, ValueError):
        return False


def pdf_locale(locale):
    """Мова підписів PDF: власна, якщо шрифти покривають її писемність, інакше ``pdf_locale`` пакета (напр. en)."""
    try:
        return canonical_locale(load_locale_catalog(locale).get("pdf_locale") or locale)
    except (OSError, ValueError):
        return canonical_locale(locale)


_CATALOG_CACHE = {}
_CATALOG_MEMO = {}


def available_locales():
    root = _project_root() / "locales"
    out = []
    if root.is_dir():
        for path in sorted(root.glob("*.json")):
            locale = path.stem
            try:
                catalog = load_locale_catalog(locale)
            except (OSError, json.JSONDecodeError, ValueError) as exc:
                logging.getLogger(__name__).warning(
                    "Ignoring invalid locale package %s: %s", path.name, exc
                )
                continue
            out.append((catalog.get("name", locale), locale))
    if not out:
        raise RuntimeError(f"No valid locale packages found in {root}")

    def order(item):                     # v3.9.0: uk, en — першими; решта — за англійською назвою мови
        code = item[1]
        try:
            english = Locale.parse(canonical_locale(code).replace("-", "_")).get_display_name("en") or code
        except (UnknownLocaleError, ValueError):
            english = code
        return (0 if code == "uk" else 1 if code == "en" else 2, english.casefold(), code)

    return sorted(out, key=order)

# Generic yes/no switches.
YES = "yes"
NO = "no"

# Embossing modes.
EMB_SAME = "emb_same"
EMB_ONE = "emb_one"
EMB_ANY = "emb_any"

# Debossing modes.
DEB_SAME = "deb_same"
DEB_MIX = "deb_mix"

# Foil cliche modes.
FC_ONE = "fc_one"
FC_PLAIN = "fc_plain"
FC_MIXED = "fc_mixed"
FC_ANY = "fc_any"

# Calculation modes.
CALC_LIGHT = "calc_light"
CALC_MEDIUM = "calc_medium"
CALC_HEAVY = "calc_heavy"
CALC_MANUAL = "calc_manual"

YES_NO_ALIASES = {
    "yes": YES, "так": YES, "дозволено": YES, "allowed": YES, "true": YES, "1": YES, "1.0": YES,
    "no": NO, "ні": NO, "заборонено": NO, "forbidden": NO, "false": NO, "0": NO, "0.0": NO,
}

EMB_LABELS_UK = {
    EMB_SAME: "Тільки однорідний аркуш",
    EMB_ONE: "Один елемент + без конгреву",
    EMB_ANY: "Будь-який мікс",
}
EMB_ALIASES_UK = {
    "тільки однорідний аркуш": EMB_SAME,
    "однорідний": EMB_SAME,
    "один елемент + без конгреву": EMB_ONE,
    "один елемент": EMB_ONE,
    "будь-який мікс": EMB_ANY,
    "будь-який мікс": EMB_ANY,
    "будь-який": EMB_ANY,
    "мікс": EMB_ANY,
}

DEB_LABELS_UK = {
    DEB_SAME: "Тільки однорідний аркуш",
    DEB_MIX: "Разом із деталями без Debossing",
}
DEB_ALIASES_UK = {
    "тільки однорідний аркуш": DEB_SAME,
    "однорідний": DEB_SAME,
    "разом із деталями без debossing": DEB_MIX,
    "разом": DEB_MIX,
    "мікс": DEB_MIX,
}

FC_LABELS_UK = {
    FC_ONE: "У стовпці лише один елемент",
    FC_PLAIN: "Один елемент і деталі без фольги",
    FC_MIXED: "Різні елементи фольги, крім деталей без фольги",
    FC_ANY: "Різні елементи фольги + елементи без фольги",
}
FC_ALIASES_UK = {
    "у стовпці лише один елемент": FC_ONE,
    "один елемент і деталі без фольги": FC_PLAIN,
    "різні елементи фольги, крім деталей без фольги": FC_MIXED,
    "різні елементи фольги + елементи без фольги": FC_ANY,
    "різні елементи фольги": FC_ANY,
}

CALC_LABELS_UK = {
    CALC_LIGHT: "Легкий",
    CALC_MEDIUM: "Середній",
    CALC_HEAVY: "Важкий",
    CALC_MANUAL: "Ручний",
}
CALC_ALIASES_UK = {
    "легкий": CALC_LIGHT,
    "середній": CALC_MEDIUM,
    "важкий": CALC_HEAVY,
    "ручний": CALC_MANUAL,
    "Легкий": CALC_LIGHT,
    "Середній": CALC_MEDIUM,
    "Важкий": CALC_HEAVY,
    "Ручний": CALC_MANUAL,
}

# Stable IDs for Excel sheet and column names.
SHEET_LABELS_UK = {
    "types": "Типи аркушів",
    "schemes": "Схеми",
    "matrix": "Матриця розподілу",
    "summary": "Підсумок по деталях",
    "check": "Перевірка",
    "selfcheck": "Самоперевірка",
    "variants": "Варіанти розрахунку",
    "problems": "Проблеми",
    "parts": "Деталі",
    "rules": "Правила",
    "reserve": "Резерв типів",
    "blocking": "Блокування груп",
    "price": "Ціна типів",
    "alts": "Альтернативні розкладки",
    "blockers": "Що заважає",
    "variant_chart": "Графік варіантів",
    "timing": "Час етапів",
}

COLUMN_LABELS_UK = {
    "PartName": "Деталь",
    "RequiredQty": "Замовлено, шт",
    "Colors": "Фарби (лице)",
    "Lacquer_VD": "ВД лак 1-ий прогін",
    "Lacquer_VD2": "ВД-лак 2-ий прогін",
    "Lacquer_UF": "УФ-лак (лице)",
    "Foil": "Foil",
    "Embossing": "Embossing",
    "Debossing": "Debossing",
    "FoilMax": "К-сть елементів тиснення фольгою",
    "EmbossMax": "К-сть кліше конгреву",
    "Code": "Code",
    "NewItem": "New Item number",
    "FoilColor": "Колір фольги",
    "FoilElement": "Елементи тиснення фольгою",
    "PartTolPlusPct": "Допуск угору деталі, %",
    "PartTolMinusPct": "Допуск униз деталі, %",
    "SummaryNo": "№",
    "SummaryPart": "Деталь",
    "SummaryRequiredQty": "Замовлено, шт",
    "SummaryPrintedQty": "Надруковано, шт",
    "SummaryStatus": "Статус",
    "TypeParts": "Деталі на аркуші (№ назва:позицій)",
    "TypeNetSheets": "Чистих аркушів",
}

RULE_LABELS_UK = {
    "rule.sheet_geometry": "Геометрія аркуша",
    "rule.sides": "Лице і зворот",
    "rule.colors": "Кількість фарб і написання фарб",
    "rule.cmyk_pantone": "Мікс CMYK і Pantone на одному аркуші",
    "rule.vd_lacquer": "Лак ВД",
    "rule.uf_lacquer": "Мікс УФ-лаку з деталями без УФ",
    "rule.foil_none_mix": "Мікс деталей з тисненням фольгою і деталей без тиснення фольгою на аркуші",
    "rule.foil_material_mix": "Різні матеріали фольги на одному аркуші",
    "rule.foil_cliche_mix": "Елементи фольги (кліше) в одному потоці (стовпці)",
    "rule.emboss": "Конгрев на аркуші",
    "rule.deboss": "Debossing на аркуші",
    "rule.partial_sheet": "Неповний залишковий аркуш",
    "rule.stock": "Деталі на склад",
    "rule.tolerance": "Допуск тиражу",
    "rule.makeready": "Норми приладки",
    "rule.selfcheck": "Самоперевірка",
    "rule.variants": "Варіанти розрахунку",
}

RULE_IDS_BY_LABEL = {label: key for key, label in RULE_LABELS_UK.items()}
RULE_IDS_BY_LABEL.update({
    "Кількість позицій деталі з фольгою на аркуші": "rule.foil_positions",
    "Закупівля кліше фольги": "rule.foil_die_purchase",
    "Кількість позицій деталі з конгревом на аркуші": "rule.emboss_positions",
    "Закупівля кліше конгреву": "rule.emboss_die_purchase",
    "Потоки фольги (стала машини)": "rule.foil_flows",
    "Тираж аркуша (автоматично)": "rule.sheet_quantity",
    "Кількість типів аркушів для однієї деталі": "rule.max_sheet_types_per_part",
    "Порядок оптимізації і розв’язувачі": "rule.optimization_order",
    "Ліміти часу розв’язувачів": "rule.solver_time_limits",
    "Резерв типів і порадник": "rule.type_reserve_advisor",
    "Блокування груп": "rule.group_blocking",
    "Ціна типів": "rule.type_cost",
    "Пул розкладок": "rule.layout_pool",
    "Нижня межа кількості типів": "rule.lower_bound_sheet_types",
    "Відтворюваність і кеш": "rule.reproducibility_cache",
    "Доуточнення 2–3 типів": "rule.layout_refinement",
    "Режими розрахунку": "rule.calculation_modes",
    "Суперечливі перемикачі": "rule.conflicting_switches",
    "Альтернативні розкладки": "rule.alternative_layouts",
    "Що заважає": "rule.blockers",
    "Індивідуальний допуск деталі": "rule.part_tolerance",
    "Час етапів": "rule.stage_timing",
    "Тираж, покриття, порожні значення": "rule.input_values",
    "Параметри — лише в програмі": "rule.app_settings_only",
})


def _text_key(value):
    import re
    import unicodedata
    text = unicodedata.normalize("NFKC", str(value)).strip().casefold()
    return re.sub(r"\s+", " ", text)


LEGACY_RULE_ID_ALIASES = {
    "rule." + _text_key(label).replace(" ", "_"): stable_id
    for label, stable_id in RULE_IDS_BY_LABEL.items()
}


def canonical_rule_id(value):
    key = str(value)
    return LEGACY_RULE_ID_ALIASES.get(key, key)


_FOIL_MATERIAL_ID_ALIASES = {
    "hologram": "hologram", "голограма": "hologram",
    "rose gold": "rose_gold", "rose_gold": "rose_gold", "рожеве золото": "rose_gold",
    "silver": "silver", "срібна": "silver",
    "gold": "gold", "золота": "gold",
    "copper": "copper", "мідна": "copper",
    "bronze": "bronze", "бронзова": "bronze",
    "white": "white", "біла": "white",
    "black": "black", "чорна": "black",
    "burgundy": "burgundy", "бордова": "burgundy",
    "red": "red", "червона": "red",
    "raspberry": "raspberry", "малинова": "raspberry",
    "pink": "pink", "рожева": "pink",
    "orange": "orange", "помаранчева": "orange",
    "yellow": "yellow", "жовта": "yellow",
    "amber": "amber", "бурштинова": "amber",
    "green": "green", "зелена": "green",
    "turquoise": "turquoise", "бірюзова": "turquoise",
    "light blue": "light_blue", "light_blue": "light_blue", "блакитна": "light_blue",
    "blue": "blue", "синя": "blue",
    "violet": "violet", "фіолетова": "violet",
    "gray": "gray", "grey": "gray", "сіра": "gray",
    "brown": "brown", "коричнева": "brown",
    "beige": "beige", "бежева": "beige",
    "pearl": "pearl", "перламутрова": "pearl",
    "transparent": "transparent", "прозора": "transparent",
}
FOIL_MATERIAL_ID_ALIASES = {
    _text_key(alias): material_id
    for alias, material_id in _FOIL_MATERIAL_ID_ALIASES.items()
}


UK_CATALOG = load_locale_catalog("uk")
SHEET_LABELS_UK.update(UK_CATALOG.get("sheets", {}))
COLUMN_LABELS_UK.update(UK_CATALOG.get("columns", {}))
RULE_LABELS_UK.update({
    canonical_rule_id(key): label
    for key, label in UK_CATALOG.get("rules", {}).items()
})

_UK_PARAMETER_VALUES = UK_CATALOG.get("parameter_values", {})
if "allow" in _UK_PARAMETER_VALUES:
    YES_NO_UK_ALLOW = _UK_PARAMETER_VALUES["allow"]
if "forbid" in _UK_PARAMETER_VALUES:
    YES_NO_UK_FORBID = _UK_PARAMETER_VALUES["forbid"]
for code, key in (
    (EMB_SAME, "emb_same"), (EMB_ONE, "emb_one"), (EMB_ANY, "emb_any"),
):
    if key in _UK_PARAMETER_VALUES:
        EMB_LABELS_UK[code] = _UK_PARAMETER_VALUES[key]
for code, key in (
    (DEB_SAME, "deb_same"), (DEB_MIX, "deb_mix"),
):
    if key in _UK_PARAMETER_VALUES:
        DEB_LABELS_UK[code] = _UK_PARAMETER_VALUES[key]
for code, key in (
    (FC_ONE, "fc_one"), (FC_PLAIN, "fc_plain"),
    (FC_MIXED, "fc_mixed"), (FC_ANY, "fc_any"),
):
    if key in _UK_PARAMETER_VALUES:
        FC_LABELS_UK[code] = _UK_PARAMETER_VALUES[key]
for code, key in (
    (CALC_LIGHT, "calc_light"), (CALC_MEDIUM, "calc_medium"),
    (CALC_HEAVY, "calc_heavy"), (CALC_MANUAL, "calc_manual"),
):
    if key in _UK_PARAMETER_VALUES:
        CALC_LABELS_UK[code] = _UK_PARAMETER_VALUES[key]

# Runtime engine constants still use the established Ukrainian values.
# Keep the code-keyed registry canonical, but allow those values as lookup aliases.
for labels in (EMB_LABELS_UK, DEB_LABELS_UK, FC_LABELS_UK, CALC_LABELS_UK):
    labels.update({label: label for label in tuple(labels.values())})


def normalize_yes_no(value):
    key = _text_key(value)
    return YES_NO_ALIASES.get(key)


def normalize_emboss(value):
    key = _text_key(value)
    if key in EMB_LABELS_UK:
        return key
    if key in {EMB_SAME, EMB_ONE, EMB_ANY}:
        return key
    if key in EMB_ALIASES_UK:
        return EMB_ALIASES_UK[key]
    if key in {"1", "1.0"}:
        return EMB_SAME
    if key in {"2", "2.0"}:
        return EMB_ONE
    if key in {"3", "3.0"}:
        return EMB_ANY
    return None


def normalize_deboss(value):
    key = _text_key(value)
    if key in {DEB_SAME, DEB_MIX}:
        return key
    if key in DEB_ALIASES_UK:
        return DEB_ALIASES_UK[key]
    if key in {"1", "1.0"}:
        return DEB_SAME
    if key in {"2", "2.0"}:
        return DEB_MIX
    return None


def normalize_foil_cliche(value):
    key = _text_key(value)
    if key in {FC_ONE, FC_PLAIN, FC_MIXED, FC_ANY}:
        return key
    if key in FC_ALIASES_UK:
        return FC_ALIASES_UK[key]
    if key in {"1", "1.0"}:
        return FC_ONE
    if key in {"2", "2.0"}:
        return FC_PLAIN
    if key in {"3", "3.0"}:
        return FC_ANY
    if key in {"4", "4.0"}:
        return FC_MIXED
    yn = normalize_yes_no(value)
    if yn == NO:
        return FC_ONE
    if yn == YES:
        return FC_ANY
    return None


def normalize_calc_mode(value):
    key = _text_key(value)
    if key in {CALC_LIGHT, CALC_MEDIUM, CALC_HEAVY, CALC_MANUAL}:
        return key
    return CALC_ALIASES_UK.get(key)


def sheet_label(key):
    return SHEET_LABELS_UK[key]


def column_label(key):
    return COLUMN_LABELS_UK[key]


def rule_label(key):
    key = canonical_rule_id(key)
    if key in RULE_LABELS_UK:
        return RULE_LABELS_UK[key]
    inverse = {label: rule_id for rule_id, label in RULE_LABELS_UK.items()}
    return inverse.get(key, key)


def localized_rule_label(key, locale="uk", fallback=None):
    """Return a display label for a stable rule ID in the requested locale."""
    key = canonical_rule_id(key)
    default = RULE_LABELS_UK.get(key, fallback)
    if default is None:
        return str(key)
    return tr(locale, "rules", key, default)


def localized_rule_description(key, locale="uk", fallback=None):
    """Return the detailed, locale-specific explanation for a stable rule ID."""
    key = canonical_rule_id(key)
    return tr(locale, "rule_descriptions", key, fallback)


def rule_id(label):
    if label in RULE_IDS_BY_LABEL:
        return RULE_IDS_BY_LABEL[label]
    key = canonical_rule_id(label)
    if key in RULE_LABELS_UK:
        return key
    raise KeyError(f"No stable rule ID registered for {label!r}")


def canonical_foil_material_id(value):
    key = _text_key(value)
    return FOIL_MATERIAL_ID_ALIASES.get(key, str(value))


def localized_foil_material_label(value, locale="uk"):
    material_id = canonical_foil_material_id(value)
    return tr(locale, "foil_material_labels", material_id, fallback=str(value))


I18N_META_SHEET = "__i18n"


def read_i18n_metadata(workbook):
    sheets = {}
    columns = {}
    if I18N_META_SHEET not in workbook.sheetnames:
        return sheets, columns
    ws = workbook[I18N_META_SHEET]
    for kind, key, label in ws.iter_rows(min_row=2, values_only=True):
        if kind == "sheet" and key:
            sheets[str(key)] = str(label or "")
        elif kind == "column" and key:
            columns[str(key)] = str(label or "")
    return sheets, columns


def read_i18n_locale(workbook):
    """Return the locale recorded in ``__i18n``, or None for legacy workbooks."""
    if I18N_META_SHEET not in workbook.sheetnames:
        return None
    for kind, key, value in workbook[I18N_META_SHEET].iter_rows(min_row=2, values_only=True):
        if kind == "meta" and key == "locale" and value:
            return str(value)
    return None


def localized_catalog(locale="uk"):
    return load_locale_catalog(locale)


def is_source_locale(locale="uk"):
    return localized_catalog(locale).get("catalog_role") == "source"


def plural_category(locale, count):
    """Return the CLDR cardinal plural category for any locale known to Babel."""
    try:
        number = Decimal(str(count))
    except (InvalidOperation, TypeError, ValueError) as exc:
        raise ValueError(f"Invalid plural count: {count!r}") from exc
    if not number.is_finite():
        raise ValueError(f"Plural count must be finite: {count!r}")

    locale_code = canonical_locale(locale).replace("-", "_")
    try:
        return str(Locale.parse(locale_code).plural_form(number))
    except (UnknownLocaleError, ValueError) as exc:
        raise ValueError(f"CLDR plural rules are not available for locale: {locale!r}") from exc


def plural_count(locale, key, count):
    """Format a localized count using its CLDR category and catalog forms."""
    locale_code = canonical_locale(locale)
    forms = localized_catalog(locale_code).get("plural_forms", {}).get(key)
    if not isinstance(forms, dict):
        raise KeyError(f"Missing plural forms for {locale_code!r}/{key!r}")
    category = plural_category(locale_code, count)
    template = forms.get(category, forms.get("other"))
    if not isinstance(template, str):
        raise KeyError(f"Missing {category!r} plural form for {locale_code!r}/{key!r}")
    try:
        return template.format(count=count)
    except (IndexError, KeyError, ValueError) as exc:
        raise ValueError(f"Invalid plural format for {locale_code!r}/{key!r}") from exc


def tr(locale, section, key, fallback=None):
    if section in {"rules", "rule_descriptions"}:
        key = canonical_rule_id(key)
    catalog = localized_catalog(locale)
    value = (catalog.get(section) or {}).get(key)
    if value is not None:
        return str(value)
    if fallback is not None:
        return str(fallback)
    return str(key)


def translate_text(locale, section, text):
    """Translate display text through one or more locale-specific maps.

    Order (v3.8.1): exact text in the requested sections and ``common_text``;
    leading/trailing spaces and multi-line text are handled piecewise;
    templates ``<section>_patterns`` / ``common_patterns`` with ``{0}``, ``{1}`` …
    (captured values are translated recursively, unknown values — e.g. part
    names — stay unchanged); finally phrase maps ``<section>_fragments``.
    A language package therefore localizes dynamic GUI, Excel and PDF texts
    without changes in program logic or screen forms.
    """
    return _translate_text(locale, section, text, 0)


_PATTERN_CACHE = {}
_TEXT_CACHE = {}
_TEXT_CACHE_LIMIT = 50000
_FRAGMENT_CACHE = {}
COMMON_TEXT_SECTION = "common_text"
COMMON_PATTERN_SECTION = "common_patterns"


def _compiled_patterns(locale, name, patterns):
    key = (canonical_locale(locale), name, id(patterns), len(patterns))
    cached = _PATTERN_CACHE.get(key)
    if cached is not None:
        return cached
    out = []
    for index, item in enumerate(patterns):
        if not (isinstance(item, (list, tuple)) and len(item) == 2):
            continue
        source, target = str(item[0]), str(item[1])
        parts = uregex.split(r"\{(\d+)\}", source)
        literals, groups = parts[0::2], parts[1::2]
        if not groups or any(not lit for lit in literals[1:-1]):
            continue          # adjacent placeholders are ambiguous — ignored
        # Specific templates first (longest literal text). Generic separators
        # ("{0}; {1}", "{0}, {1}" …) go last, in the order given by the package:
        # the earlier separator splits first.
        generic = not literals[0] and not literals[-1] and len(groups) == 2
        out.append(((literals, groups), target,
                    (1, index) if generic else (0, -(len(source) - 3 * len(groups)))))
    out.sort(key=lambda x: x[2])
    _PATTERN_CACHE[key] = out
    return out


def _match_pattern(compiled, value):
    """Linear matching (no regex backtracking): literal pieces left to right."""
    literals, groups = compiled
    head, tail = literals[0], literals[-1]
    if not value.startswith(head) or (tail and not value.endswith(tail)):
        return None
    end = len(value) - len(tail)
    pos = len(head)
    if end <= pos:
        return None
    values = {}
    for i, group in enumerate(groups):
        lit = literals[i + 1]
        if i == len(groups) - 1:
            values[group] = value[pos:end]
            break
        j = value.find(lit, pos + 1, end)
        if j < 0:
            return None
        values[group] = value[pos:j]
        pos = j + len(lit)
    # A captured value must not contain a literal piece of the same template:
    # that means two messages were joined in one cell — they are split by a
    # generic separator template instead (no cross-message matches).
    pieces = [lit.strip() for lit in literals if len(lit.strip()) >= 3]
    if any(piece in v for piece in pieces for v in values.values()):
        return None
    if any(not v for v in values.values()):
        return None
    return values


def _compiled_fragments(catalog, name):
    fragments = catalog.get(f"{name}_fragments") or {}
    key = (catalog.get("locale"), name, id(fragments), len(fragments))
    cached = _FRAGMENT_CACHE.get(key)
    if cached is not None:
        return cached
    out = []
    word = r"[\p{L}\p{M}\p{N}\p{Pc}]"
    for source in sorted(fragments, key=len, reverse=True):
        if not source:
            continue
        left = rf"(?<!{word})" if uregex.fullmatch(word, source[0]) else ""
        right = rf"(?!{word})" if uregex.fullmatch(word, source[-1]) else ""
        out.append((uregex.compile(left + uregex.escape(source) + right, uregex.IGNORECASE),
                    str(fragments[source])))
    _FRAGMENT_CACHE[key] = out
    return out


def _translate_text(locale, section, text, depth):
    value = str(text)
    sections = (section,) if isinstance(section, str) else tuple(section or ())
    catalog = localized_catalog(locale)
    if catalog.get("catalog_role") == "source" or not value.strip():
        return value
    cache_key = (catalog.get("locale"), id(catalog), sections, value)
    cached = _TEXT_CACHE.get(cache_key)
    if cached is not None:
        return cached
    if len(_TEXT_CACHE) > _TEXT_CACHE_LIMIT:
        _TEXT_CACHE.clear()
    result = _translate_text_uncached(catalog, locale, sections, value, depth)
    _TEXT_CACHE[cache_key] = result
    return result


def _translate_text_uncached(catalog, locale, sections, value, depth):
    for name in sections + (COMMON_TEXT_SECTION,):
        translated = (catalog.get(name) or {}).get(value)
        if translated is not None:
            return str(translated)
    if depth < 12:
        core = value.strip()
        if core != value:
            lead = value[:len(value) - len(value.lstrip())]
            trail = value[len(value.rstrip()):]
            return lead + _translate_text(locale, sections, core, depth + 1) + trail
        if '\n' in value:
            return '\n'.join(_translate_text(locale, sections, line, depth + 1)
                             for line in value.split('\n'))
        for name in tuple(f"{n}_patterns" for n in sections) + (COMMON_PATTERN_SECTION,):
            for compiled, target, _ in _compiled_patterns(locale, name, catalog.get(name) or []):
                found = _match_pattern(compiled, value)
                if found is None:
                    continue
                args = {k: _translate_text(locale, sections, v, depth + 1) for k, v in found.items()}
                return uregex.sub(r"\{(\d+)\}", lambda g: args.get(g.group(1), g.group(0)), target)
    for name in sections:
        for rx, replacement in _compiled_fragments(catalog, name):
            value = rx.sub(lambda _m, r=replacement: r, value)
    return value


def localized_sheets(locale="uk"):
    catalog = localized_catalog(locale)
    out = dict(SHEET_LABELS_UK)
    out.update(catalog.get("sheets", {}))
    return out


def localized_columns(locale="uk"):
    catalog = localized_catalog(locale)
    out = dict(COLUMN_LABELS_UK)
    out.update(catalog.get("columns", {}))
    return out


def canonicalize_localized_text(value, locale="uk", sections=("excel_text", "ui_text")):
    """Map localized display values and fragments back to their source."""
    text = str(value)
    if is_source_locale(locale):
        return text
    catalog = localized_catalog(locale)
    for section in tuple(sections) + (COMMON_TEXT_SECTION,):
        mapping = catalog.get(section) or {}
        exact = {translated: source for source, translated in mapping.items()
                 if isinstance(translated, str)}
        if text in exact:
            return exact[text]
    # v3.8.1: reverse templates (target -> source), captured values recursively
    reverse = [[target, source] for source, target in (catalog.get(COMMON_PATTERN_SECTION) or [])
               if isinstance(source, str) and isinstance(target, str)]
    for compiled, target, _ in _compiled_patterns(locale, "~reverse", reverse):
        found = _match_pattern(compiled, text)
        if found is None:
            continue
        args = {k: canonicalize_localized_text(v, locale, sections) for k, v in found.items()}
        return uregex.sub(r"\{(\d+)\}", lambda g: args.get(g.group(1), g.group(0)), target)
    for section in sections:
        fragments = catalog.get(f"{section}_fragments") or {}
        reverse_fragments = {
            translated: source for source, translated in fragments.items()
            if isinstance(translated, str)
        }
        for translated in sorted(reverse_fragments, key=len, reverse=True):
            left = (r"(?<![\p{L}\p{M}\p{N}\p{Pc}])"
                    if translated and uregex.fullmatch(
                        r"[\p{L}\p{M}\p{N}\p{Pc}]", translated[0])
                    else "")
            right = (r"(?![\p{L}\p{M}\p{N}\p{Pc}])"
                     if translated and uregex.fullmatch(
                         r"[\p{L}\p{M}\p{N}\p{Pc}]", translated[-1])
                     else "")
            text = uregex.sub(
                left + uregex.escape(translated) + right,
                str(reverse_fragments[translated]), text, flags=uregex.IGNORECASE)
    return text


def translate_schema_abbreviations(locale, text):
    """Translate fixed schema prefixes without changing the engine's canonical labels."""
    value = str(text)
    catalog = localized_catalog(locale)
    source_locale = catalog.get("catalog_role") == "source"
    prefixes_uk = {
        "Ф:": "foil", "К:": "emboss", "Деб:": "deboss",
        "ВД 1:": "aqueous_1", "ВД 2:": "aqueous_2", "УФ:": "uv",
        "Зв:": "back", "Зв ВД 1:": "back_aqueous_1",
        "Зв ВД 2:": "back_aqueous_2", "Зв УФ:": "back_uv", "P:": "pantone",
    }
    labels = catalog.get("schema_abbreviations") or {}
    for prefix, key in sorted(prefixes_uk.items(), key=lambda item: len(item[0]), reverse=True):
        label = labels.get(key)
        if not label or source_locale:
            continue
        if prefix == "P:":
            value = uregex.sub(r"(?<![\p{L}\p{M}\p{N}\p{Pc}])P:", str(label), value)
        else:
            value = uregex.sub(r"(?m)(^|\n)([ \t]*)" + uregex.escape(prefix),
                               lambda match: match.group(1) + match.group(2) + str(label), value)
    return value


_TIMING_STAGE_IDS = {
    "1 Читання входу і норм": "input_and_norms",
    "2 Евристика": "heuristic",
    "3 Точна модель по групах": "exact_model",
    "4 Порадник «що прибере тип»": "type_removal_advisor",
    "5 Блокування груп": "group_blocking",
    "6 Ціна типів": "type_cost",
    "7 Альтернативні розкладки": "alternative_layouts",
    "8 Що заважає": "blockers",
    "9 Варіанти розрахунку": "calculation_variants",
    "10 Excel-результат": "excel_result",
    "11 PDF схем": "pdf_export",
    "12 Самоперевірка V01–V54": "selfcheck",
}


def localized_timing_stage(value, locale="uk"):
    stage_id = _TIMING_STAGE_IDS.get(str(value))
    if stage_id is None:
        return None, str(value)
    return stage_id, tr(locale, "timing_stages", stage_id, fallback=str(value))

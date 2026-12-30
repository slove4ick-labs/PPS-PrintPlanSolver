"""Targeted Stage 6-7 localization and cross-locale consistency checks.

Run separately with ``python tests/i18n_check.py`` or as part of
``06_run_tests.bat``. No full optimization benchmark is performed here.
"""
from pathlib import Path
import json
import hashlib
import re
import shutil
import sys
import tempfile
from unittest.mock import patch


def run_all(root, tmp):
    root, tmp = Path(root), Path(tmp)
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    tmp.mkdir(parents=True, exist_ok=True)

    from openpyxl import Workbook, load_workbook
    from engine import input_template as IT
    from engine import processor as E
    from engine.i18n_keys import (
        COLUMN_LABELS_UK, RULE_IDS_BY_LABEL, SHEET_LABELS_UK, available_locales,
        canonical_rule_id, localized_columns,
        localized_catalog, localized_foil_material_label, localized_rule_description,
        localized_rule_label, localized_sheets, translate_schema_abbreviations,
        plural_category, plural_count,
        validate_locale_catalog,
    )

    out = []

    def safe(name, fn):
        try:
            ok, detail = fn()
        except Exception as exc:
            ok, detail = False, f'{type(exc).__name__}: {exc}'
        out.append(('i18n stage 6', name, bool(ok), str(detail)[:800]))

    def catalogs_and_rule_ids():
        def reject_duplicate_keys(pairs):
            result = {}
            for key, value in pairs:
                if key in result:
                    raise ValueError(f'duplicate JSON key: {key}')
                result[key] = value
            return result

        catalogs = {
            code: json.loads((root / 'locales' / f'{code}.json').read_text(encoding='utf-8'),
                             object_pairs_hook=reject_duplicate_keys)
            for code in ('uk', 'en')
        }
        expected = {E.rule_id(name): name for name in E.SPECS}
        missing = {
            code: sorted(set(expected) - set(catalogs[code].get('rules', {})))
            for code in catalogs
        }
        missing_descriptions = sorted(
            set(expected) - set(catalogs['en'].get('rule_descriptions', {}))
        )
        mismatched_uk = [
            (key, name, catalogs['uk']['rules'].get(key))
            for key, name in expected.items()
            if catalogs['uk']['rules'].get(key) != name
        ]
        labels_ok = all(
            localized_rule_label(key, 'en') == catalogs['en']['rules'][key]
            for key in expected
        )
        neutral_ids_ok = all(re.fullmatch(r'rule\.[a-z0-9_]+', key) for key in expected)
        legacy_ids_ok = all(
            canonical_rule_id('rule.' + re.sub(r'\s+', '_', label.casefold())) == stable_id
            and localized_rule_label('rule.' + re.sub(r'\s+', '_', label.casefold()), 'en')
            == catalogs['en']['rules'][stable_id]
            and localized_rule_description('rule.' + re.sub(r'\s+', '_', label.casefold()), 'en')
            == catalogs['en']['rule_descriptions'][stable_id]
            for label, stable_id in RULE_IDS_BY_LABEL.items()
        )
        material_labels_ok = (
            localized_foil_material_label('срібна', 'en') == 'Silver'
            and localized_foil_material_label('gold', 'uk') == 'золота'
        )
        result_catalogs_ok = all(
            set(SHEET_LABELS_UK).issubset(catalogs[code].get('sheets', {}))
            and set(COLUMN_LABELS_UK).issubset(catalogs[code].get('columns', {}))
            and all(len(label) <= 31 and not any(char in label for char in ':/\\?*[]')
                    for label in catalogs[code]['sheets'].values())
            and set(catalogs[code].get('schema_abbreviations', {})) == {
                'foil', 'emboss', 'deboss', 'aqueous_1', 'aqueous_2', 'uv', 'back',
                'back_aqueous_1', 'back_aqueous_2', 'back_uv', 'pantone'
            }
            and set(catalogs[code].get('timing_stages', {})) == {
                'input_and_norms', 'heuristic', 'exact_model', 'type_removal_advisor',
                'group_blocking', 'type_cost', 'alternative_layouts', 'blockers',
                'calculation_variants', 'excel_result', 'pdf_export', 'selfcheck'
            }
            for code in catalogs
        )
        descriptions_ok = not missing_descriptions and all(
            isinstance(catalogs['en']['rule_descriptions'].get(key), str)
            and catalogs['en']['rule_descriptions'][key].strip()
            and not re.search(r'[\u0400-\u04FF]',
                              catalogs['en']['rule_descriptions'][key])
            and not re.search(r'\{[^{}]+\}', catalogs['en']['rule_descriptions'][key]
                              .replace('{L}', '').replace('{S}', '').replace('{P}', '')
                              .replace('{FF}', '').replace('{MF}', '').replace('{POS}', '')
                              .replace('{SPOS}', '').replace('{PLAIN}', '').replace('{FOILG}', ''))
            for key in expected
        )
        return (not any(missing.values()) and not mismatched_uk and labels_ok
                and neutral_ids_ok and legacy_ids_ok and material_labels_ok and descriptions_ok
                and result_catalogs_ok,
                {'rules': len(expected), 'missing': missing,
                 'missing_descriptions': missing_descriptions[:3],
                 'uk_mismatch': mismatched_uk[:3], 'neutral_ids': neutral_ids_ok,
                 'legacy_ids': legacy_ids_ok, 'material_labels': material_labels_ok,
                 'result_catalogs': result_catalogs_ok})

    safe('catalog JSON has unique keys and both locales label every rule by stable ID',
         catalogs_and_rule_ids)

    def locale_plural_forms_and_glossary():
        catalogs = {locale: localized_catalog(locale) for locale in ('uk', 'en')}
        from babel import Locale
        import engine.i18n_keys as i18n_keys

        expected_categories = {
            locale: set(Locale.parse(locale).plural_form.tags) | {'other'}
            for locale in catalogs
        }
        plural_keys = {'position', 'column', 'row', 'flow'}
        glossary_keys = set(catalogs['uk'].get('glossary', {}))
        catalog_shapes_ok = all(
            set(catalogs[locale].get('plural_forms', {})) == plural_keys
            and all(set(forms) == expected_categories[locale]
                    for forms in catalogs[locale]['plural_forms'].values())
            for locale in catalogs
        )
        glossary_ok = (
            bool(glossary_keys)
            and glossary_keys == set(catalogs['en'].get('glossary', {}))
            and all(str(value).strip() for catalog in catalogs.values()
                    for value in catalog['glossary'].values())
        )
        boundaries_ok = (
            [plural_category('uk', n) for n in (1, 2, 5, 11, 21, 22, 25, 1.5)]
            == ['one', 'few', 'many', 'many', 'one', 'few', 'many', 'other']
            and [plural_category('en', n) for n in (1, 2, 1.0)]
            == ['one', 'other', 'other']
            and plural_count('uk', 'position', 22) == '22 позиції'
            and plural_count('en', 'position', 1) == '1 position'
            and plural_count('en', 'position', 2) == '2 positions'
            and E.grid_text(1, 1, 'en') == '1 column × 1 row'
            and E.grid_text(2, 5, 'uk') == '2 стовпці × 5 рядів'
        )

        synthetic = json.loads(json.dumps(catalogs['en']))
        synthetic['locale'] = 'pl'
        synthetic['name'] = 'Synthetic Polish'
        polish_categories = set(Locale.parse('pl').plural_form.tags) | {'other'}
        for forms in synthetic['plural_forms'].values():
            forms.clear()
            forms.update({category: '{count} test' for category in polish_categories})
        synthetic_valid = validate_locale_catalog(synthetic, 'pl') is synthetic
        unsupported = json.loads(json.dumps(synthetic))
        unsupported['locale'] = 'zz'
        unsupported_locale_rejected = False
        try:
            validate_locale_catalog(unsupported, 'zz')
        except ValueError:
            unsupported_locale_rejected = True
        missing_font = json.loads(json.dumps(synthetic))
        missing_font['pdf_fonts']['regular'] = 'missing-font.ttf'
        missing_font_rejected = False
        try:
            validate_locale_catalog(missing_font, 'pl')
        except ValueError as exc:
            missing_font_rejected = 'missing PDF font' in str(exc)
        polish_plural_rules = (
            plural_category('pl', 1) == 'one'
            and plural_category('pl', 2) == 'few'
            and plural_category('pl', 5) == 'many'
        )
        unknown_locale_rejected = False
        try:
            localized_catalog('zz')
        except FileNotFoundError:
            unknown_locale_rejected = True
        empty_locale_rejected = False
        try:
            localized_catalog('')
        except ValueError:
            empty_locale_rejected = True
        frozen_root_ok = False
        frozen_executable = tmp / 'portable' / 'PrintPlanSolver.exe'
        with patch.object(i18n_keys.sys, 'frozen', True, create=True), \
                patch.object(i18n_keys.sys, 'executable', str(frozen_executable)):
            frozen_root_ok = i18n_keys._project_root() == frozen_executable.parent.resolve()
        return (catalog_shapes_ok and glossary_ok and boundaries_ok and synthetic_valid
                and polish_plural_rules and unknown_locale_rejected and empty_locale_rejected
                and unsupported_locale_rejected and missing_font_rejected and frozen_root_ok, {
            'plural_categories': {locale: sorted(expected_categories[locale]) for locale in catalogs},
            'glossary_terms': len(glossary_keys),
            'boundaries_ok': boundaries_ok,
            'synthetic_polish_valid': synthetic_valid,
            'polish_cldr': polish_plural_rules,
            'unknown_locale_rejected': unknown_locale_rejected,
            'empty_locale_rejected': empty_locale_rejected,
            'unsupported_locale_rejected': unsupported_locale_rejected,
            'missing_font_rejected': missing_font_rejected,
            'frozen_resource_root': frozen_root_ok,
        })

    safe('CLDR plural categories and bilingual glossary are complete',
         locale_plural_forms_and_glossary)

    def localized_rule_text_uses_catalog_templates():
        item = {
            'rule_name': 'rule.test',
            'rule_label': 'Test rule',
            'sheet': 'Parts',
            'source_columns': ['PartName'],
            'plain_language': 'A test explanation.',
            'active_parameters': {},
        }
        uk_text = E.rule_text([item], 'uk')
        en_text = E.rule_text([item], 'en')
        return ('Лист: Parts' in uk_text and 'Колонки: PartName' in uk_text
                and 'Sheet: Parts' in en_text and 'Input columns: PartName' in en_text
                and not re.search(r'[\u0400-\u04ff]', en_text),
                {'uk_template': uk_text, 'en_template': en_text})

    safe('Rule text is formatted by locale catalog templates',
         localized_rule_text_uses_catalog_templates)

    def unicode_word_boundaries():
        from engine import precheck

        materials = {'red': ['red']}
        ok = (
            not E._mat_hit('caféred', 'red')
            and not E._mat_hit('αred', 'red')
            and E._mat_hit('name-red', 'red')
            and E.foil_material('caféred', materials) == 'caféred'
            and E.foil_color_norm('caféred', materials) == ('caféred', False, None)
            and E._FOIL_WORD.search('caféfoil') is None
            and precheck.NOTE_RX.search('cafénew') is None
            and precheck.NOTE_RX.search('new item') is not None
        )
        return ok, {'accented_latin': E.foil_material('caféred', materials),
                    'foil_word_inside': bool(E._FOIL_WORD.search('caféfoil'))}

    safe('Unicode-aware word boundaries do not match inside non-ASCII words',
         unicode_word_boundaries)

    def unambiguous_number_formats():
        parsed = {
            'space_group': E.number('1 234', 'n', True),
            'narrow_space_decimal': E.number('1\u202f234,56', 'n'),
            'comma_group_decimal': E.number('1,234.56', 'n'),
            'dot_group_decimal': E.number('1.234,56', 'n'),
            'repeated_comma_groups': E.number('1,234,567', 'n', True),
            'repeated_dot_groups': E.number('1.234.567', 'n', True),
        }
        ambiguous = []
        for value in ('1,234', '1.234'):
            try:
                E.number(value, 'n')
            except ValueError as exc:
                ambiguous.append('неоднозначний' in str(exc))
        invalid_grouping = False
        try:
            E.number('1,23,456', 'n')
        except ValueError:
            invalid_grouping = True
        ambiguous_pct = False
        try:
            E.pct('1,234', 'TolerancePlusPct')
        except ValueError as exc:
            ambiguous_pct = 'неоднозначний' in str(exc)
        ambiguous_foil_limit = False
        try:
            E.foil_max('1,234', 'FoilMax')
        except ValueError as exc:
            ambiguous_foil_limit = 'неоднозначний' in str(exc)
        solver_settings = E.default_settings()
        solver_settings['solver'].update({
            'calc_mode': 'Ручний', 'group_time_limit_sec': '7,5',
        })
        solver_decimal = E.solver_config(solver_settings)['group_time_limit_sec']
        solver_settings['solver']['group_time_limit_sec'] = '1,234'
        solver_ambiguous = False
        try:
            E.solver_config(solver_settings)
        except ValueError as exc:
            solver_ambiguous = 'неоднозначний' in str(exc)
        ok = (parsed == {
            'space_group': 1234, 'narrow_space_decimal': 1234.56,
            'comma_group_decimal': 1234.56, 'dot_group_decimal': 1234.56,
            'repeated_comma_groups': 1234567, 'repeated_dot_groups': 1234567,
        } and ambiguous == [True, True] and invalid_grouping
              and ambiguous_pct and ambiguous_foil_limit and solver_decimal == 7.5
              and solver_ambiguous)
        return ok, {'parsed': parsed, 'ambiguous_rejected': ambiguous,
                    'invalid_grouping_rejected': invalid_grouping,
                    'pct_rejected': ambiguous_pct, 'foil_limit_rejected': ambiguous_foil_limit,
                    'solver_decimal': solver_decimal, 'solver_rejected': solver_ambiguous}

    safe('Numeric text accepts explicit grouping and rejects ambiguous separators',
         unambiguous_number_formats)

    def excel_numeric_cells_are_locale_independent():
        settings = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
        parsed_quantities = []
        text_errors = []
        for locale in ('uk', 'en'):
            local_settings = json.loads(json.dumps(settings))
            local_settings['locale'] = locale
            for value, expected_error in ((1234, False), ('1,234', True)):
                path = tmp / f'qty_{locale}_{type(value).__name__}.xlsx'
                wb = Workbook()
                ws = wb.active
                ws.title = 'Parts'
                ws.append([E.COLUMN_DEFAULTS[key] for key in E.TEMPLATE_FIELDS])
                row = {'PartName': 'Number sample', 'RequiredQty': value, 'Colors': 'Cyan'}
                ws.append([row.get(key) for key in E.TEMPLATE_FIELDS])
                wb.save(path)
                wb.close()
                try:
                    parts, _, _ = E.read_input(path, local_settings)
                    parsed_quantities.append((locale, value, parts[0]['RequiredQty']))
                    if expected_error:
                        text_errors.append(False)
                except ValueError as exc:
                    text_errors.append(expected_error and 'неоднозначний' in str(exc))
        ok = (parsed_quantities == [('uk', 1234, 1234), ('en', 1234, 1234)]
              and text_errors == [True, True])
        return ok, {'numeric_cells': parsed_quantities, 'ambiguous_text_rejected': text_errors}

    safe('Excel numeric cells stay numeric; ambiguous text is rejected in both UI locales',
         excel_numeric_cells_are_locale_independent)

    def optional_columns_and_settings_migration():
        import tempfile
        from openpyxl import Workbook

        tmpdir = Path(tempfile.mkdtemp(prefix='pps_optional_columns_'))
        path = tmpdir / 'vd_pass.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.title = 'Parts'
        ws.append([
            'PartName', 'RequiredQty', 'Colors',
            'ВД лак 1-ий прогін', 'ВД-лак 2-ий прогін', 'Lacquer_UF',
        ])
        ws.append(['A', 100, None,
                   'ВД лак матовий + ВД лак глянцевий',
                   'ВД лак матовий + ВД лак глянцевий', None])
        ws.append(['B', 100, None, None, '+ ВД лак глянцевий', None])
        wb.save(path)
        wb.close()
        parts, _, _ = E.read_input(path, E.default_settings())
        optional_ok = (
            parts[0]['BackVD2'] == 'ВД лак глянцевий'
            and parts[1]['Lacquer_VD2'] is None
            and parts[1]['BackVD2'] == 'ВД лак глянцевий'
            and parts[1]['HasBack']
        )

        legacy = json.loads(json.dumps(E.default_settings()))
        legacy['parameters'].update({
            'CMYKPantoneMix': 'Заборонено',
            'FoilClicheMix': 'Різні елементи фольги + елементи без фольги',
            'EmbossMode': 'Будь-який мікс',
            'DebossMode': 'Тільки однорідний аркуш',
        })
        legacy['solver'].update({'search_enabled': 'Так', 'calc_mode': 'Середній'})
        coded = E.resolve_parameters({}, E.default_settings())
        migrated = E.resolve_parameters({}, legacy)
        legacy_keys_ok = all(
            coded[key] == migrated[key]
            for key in ('CMYKPantoneMix', 'FoilClicheMix', 'EmbossMode', 'DebossMode')
        )
        cfg = E.solver_config(E.default_settings())
        calc_ok = (
            cfg['calc_mode'] == 'Середній'
            and E.solver_config({
                'solver': {'calc_mode': 'Легкий', 'group_time_limit_sec': 999}
            })['group_time_limit_sec'] == 10
        )
        return optional_ok and legacy_keys_ok and calc_ok, {
            'optional_columns': optional_ok,
            'legacy_settings': legacy_keys_ok,
            'calculation_mode': calc_ok,
        }

    safe('VD pass columns and legacy settings keep new and old values compatible',
         optional_columns_and_settings_migration)

    def input_aliases_are_locale_independent():
        settings = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
        locales = [code for _, code in available_locales()]
        keys = list(E.TEMPLATE_FIELDS)
        values = {
            'PartName': 'i18n sample', 'RequiredQty': 1200, 'Colors': 'Cyan; Magenta',
            'Lacquer_VD': 'Glossy', 'FoilColor': 'Silver', 'FoilElement': 'Leaf',
        }
        snapshots = []
        headers_complete = True
        for header_locale in locales:
            headers = [label for _, label in IT._headers(settings, header_locale)]
            normalized = [E.attr_key(label) for label in headers]
            headers_complete = (headers_complete and len(headers) == len(keys)
                                and len(set(normalized)) == len(keys))
            path = tmp / f'input_headers_{header_locale}.xlsx'
            wb = Workbook()
            ws = wb.active
            ws.title = 'Parts'
            ws.append(headers)
            ws.append([values.get(key) for key in keys])
            wb.save(path)
            wb.close()
            for ui_locale in locales:
                locale_settings = json.loads(json.dumps(settings))
                locale_settings['locale'] = ui_locale
                parts, params, issues = E.read_input(path, locale_settings)
                snapshots.append((header_locale, ui_locale, parts, params, issues))

        reference = (snapshots[0][2], snapshots[0][3], snapshots[0][4])
        parsed_equally = all((parts, params, issues) == reference
                             for _, _, parts, params, issues in snapshots)
        material_ids = []
        for alias in ('Silver', 'Срібний'):
            path = tmp / f'foil_alias_{len(material_ids)}.xlsx'
            wb = Workbook()
            ws = wb.active
            ws.title = 'Parts'
            ws.append([label for _, label in IT._headers(settings, 'en')])
            row = dict(values, PartName=f'foil alias {len(material_ids)}', FoilColor=alias)
            ws.append([row.get(key) for key in keys])
            wb.save(path)
            wb.close()
            parts_by_locale = []
            for ui_locale in locales:
                locale_settings = json.loads(json.dumps(settings))
                locale_settings['locale'] = ui_locale
                parts, _, _ = E.read_input(path, locale_settings)
                parts_by_locale.append(parts[0]['_Mat'])
            material_ids.append(parts_by_locale)
        input_keywords = set(settings.get('lacquer_keywords') or ())
        keywords_ok = {'лак', 'уф', 'glossy', 'varnish'} <= input_keywords
        aliases_ok = all(values == ['silver'] * len(locales) for values in material_ids)
        return (headers_complete and parsed_equally and len(reference[0]) == 1
                and reference[0][0]['PartName'] == values['PartName']
                and aliases_ok and keywords_ok,
                {'locales': locales, 'header_sets': len(locales),
                 'header_ui_pairs': len(snapshots), 'same_parse': parsed_equally,
                 'foil_alias_ids': material_ids, 'keyword_aliases': keywords_ok})

    safe('Every supported locale header parses identically under every UI locale',
         input_aliases_are_locale_independent)

    def localized_templates_round_trip():
        settings = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
        locales = [code for _, code in available_locales()]
        checks = {}
        for locale in locales:
            local_settings = json.loads(json.dumps(settings))
            local_settings['locale'] = locale
            generated = IT.build_template(str(tmp / f'template_{locale}'), local_settings,
                                          stem=f'Input_Template_{locale.upper()}')
            wb = load_workbook(generated['xlsx'], data_only=True)
            try:
                expected_sheets = [
                    local_settings['sheets']['parts'],
                    IT._template_sheet_names(locale)['rules'],
                    IT._template_sheet_names(locale)['columns'],
                    IT._template_sheet_names(locale)['rows'],
                    IT._template_sheet_names(locale)['parsed'],
                ]
                sheets_match = wb.sheetnames == expected_sheets
                parts_ws = wb[expected_sheets[0]]
                headers = [parts_ws.cell(1, col).value
                           for col in range(1, len(E.TEMPLATE_FIELDS) + 1)]
                expected_headers = [label for _, label in IT._headers(local_settings, locale)]
                rows_guide = wb[IT._template_sheet_names(locale)['rows']]
                row_headers = [rows_guide.cell(1, col).value for col in range(1, 6)]
                parsed_count = wb[IT._template_sheet_names(locale)['parsed']].max_row - 1
                conditions = wb[IT._template_sheet_names(locale)['rules']]
                title = str(conditions['A1'].value or '')
                guide_text = '\n'.join(str(cell.value or '')
                                       for row in conditions.iter_rows()
                                       for cell in row)
                column_hint = next(
                    (str(conditions.cell(row, col).value or '')
                     for row in range(1, conditions.max_row + 1)
                     for col in range(1, conditions.max_column + 1)
                     if 'A blank name' in str(conditions.cell(row, col).value or '')),
                    '',
                )
                quantity_hint = next(
                    (str(conditions.cell(row, col).value or '')
                     for row in range(1, conditions.max_row + 1)
                     for col in range(1, conditions.max_column + 1)
                     if 'Whole number >= 0' in str(conditions.cell(row, col).value or '')),
                    '',
                )
            finally:
                wb.close()

            parsed, _, _ = E.read_input(generated['xlsx'], local_settings)
            keywords = localized_catalog(locale).get('input_keywords', {}).get('lacquer', [])
            keyword_hints_present = all(word in guide_text for word in keywords[:12])
            material_names_present = all(
                localized_foil_material_label(key, locale) in guide_text
                for key in local_settings['foil_materials']
            )
            if locale == 'en':
                localized_hints = (
                    title.startswith('Input template')
                    and not re.search(r'[\u0400-\u04ff]', title)
                    and row_headers == ['Excel row', 'PartName', 'Level',
                                        'What this example demonstrates', 'Calculator message']
                    and bool(column_hint)
                    and bool(quantity_hint)
                    and not re.search(r'[\u0400-\u04ff]', column_hint + quantity_hint)
                    and 'A value without a coating keyword' in guide_text
                )
                keyword_hints_present = keyword_hints_present and localized_hints
            checks[locale] = (
                generated['errors'] == 0 and len(parsed) == generated['parts']
                and sheets_match and headers == expected_headers and parsed_count == generated['parts']
                and keyword_hints_present and material_names_present
            )
        return all(checks.values()), {'locales': checks}

    safe('Localized templates keep translated headers, hints, keywords and self-parse',
         localized_templates_round_trip)

    def localized_result_and_emergency_report():
        result_path = tmp / 'localized_result.xlsx'
        wb = Workbook()
        wb.remove(wb.active)
        E.add_sheet(wb, E.SHEETS['check'], ['Показник', 'Значення'],
                    [['Статус', 'ПОМИЛКА'], ['Проблем не виявлено', '—']])
        E.add_i18n_metadata(wb, 'en')
        wb.save(result_path)
        wb.close()
        E.localize_result_workbook(result_path, 'en')
        localized = load_workbook(result_path, data_only=True)
        try:
            check_ws = localized['Check']
            from engine.i18n_keys import read_i18n_locale, read_i18n_metadata
            sheet_ids, column_ids = read_i18n_metadata(localized)
            result_ok = ([check_ws.cell(1, col).value for col in (1, 2)] == ['Metric', 'Value']
                         and check_ws['A2'].value == 'Status' and check_ws['B2'].value == 'ERROR'
                         and check_ws['A3'].value == 'No problems found'
                         and localized[E.I18N_META_SHEET].sheet_state == 'hidden'
                         and read_i18n_locale(localized) == 'en'
                         and all(key in sheet_ids for key in ('types', 'timing', 'variant_chart'))
                         and all(key in column_ids for key in (
                             'SummaryNo', 'SummaryPart', 'SummaryRequiredQty',
                             'SummaryPrintedQty', 'SummaryStatus', 'TypeParts', 'TypeNetSheets'
                         )))
        finally:
            localized.close()

        settings = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
        settings['locale'] = 'en'
        failure_dir = tmp / 'failure'
        try:
            E.run_processing(str(tmp / 'missing_input.xlsx'),
                             str(root / 'templates' / 'makeready_norms.xlsx'),
                             str(failure_dir), settings)
            return False, 'missing input unexpectedly succeeded'
        except E.ProcessingError as exc:
            emergency = load_workbook(exc.result_path, data_only=True)
            try:
                ws = emergency['Check']
                emergency_ok = ([ws.cell(1, col).value for col in (1, 2)] == ['Metric', 'Value']
                                and ws['B3'].value == 'ERROR'
                                and str(ws['B4'].value).startswith('Input workbook not found:'))
            finally:
                emergency.close()
        return result_ok and emergency_ok, {'localized_result': result_ok,
                                            'localized_failure_report': emergency_ok}

    safe('English result workbook and processing-failure workbook are localized',
         localized_result_and_emergency_report)

    def compare_new_and_legacy_results():
        from engine import compare, selfcheck

        old_path = tmp / 'legacy_uk.xlsx'
        old_wb = Workbook()
        old_wb.remove(old_wb.active)
        old_wb.create_sheet('Перевірка').append(['Показник', 'Значення'])
        old_wb['Перевірка'].append(['Кількість типів аркушів', 1])
        old_wb.create_sheet('Підсумок по деталях').append(
            ['№', 'Код', 'Деталь', 'Замовлено, шт', 'Надруковано, шт', 'Статус'])
        old_wb['Підсумок по деталях'].append([1, '001', 'Item A', 100, 100, 'OK'])
        old_wb.create_sheet('Типи аркушів').append(
            ['Тип аркуша', 'Деталі на аркуші (№ назва:позицій)', 'Чистих аркушів'])
        old_wb['Типи аркушів'].append(['T1', '#01 Item A:1', 10])
        old_wb.save(old_path)
        old_wb.close()

        new_path = tmp / 'localized_en.xlsx'
        new_wb = Workbook()
        new_wb.remove(new_wb.active)
        new_wb.create_sheet('Перевірка').append(['Показник', 'Значення'])
        new_wb['Перевірка'].append(['Кількість типів аркушів', 1])
        new_wb.create_sheet('Підсумок по деталях').append(
            ['№', 'Код', 'Деталь', 'Замовлено, шт', 'Надруковано, шт', 'Статус'])
        new_wb['Підсумок по деталях'].append([1, '001', 'Item A', 100, 100, 'OK'])
        new_wb.create_sheet('Типи аркушів').append(
            ['Тип аркуша', 'Деталі на аркуші (№ назва:позицій)', 'Чистих аркушів'])
        new_wb['Типи аркушів'].append(['T1', '#01 Item A:1', 10])
        E.add_i18n_metadata(new_wb, 'en')
        new_wb.save(new_path)
        new_wb.close()
        E.localize_result_workbook(new_path, 'en')

        old_snapshot = compare._read(old_path)
        new_snapshot = compare._read(new_path)
        selfcheck_wb = load_workbook(new_path, read_only=True)
        try:
            mapped_sheets, _ = selfcheck._result_maps(selfcheck_wb)
        finally:
            selfcheck_wb.close()
        compared_path = compare.compare_results(old_path, new_path, tmp)
        compared = load_workbook(compared_path, read_only=True)
        try:
            comparison_ok = compared.sheetnames == ['Як читати', 'Порівняння', 'Деталі', 'Розкладки']
        finally:
            compared.close()
        checks_match = (len(old_snapshot[0]) == len(new_snapshot[0])
                        and all(compare._same_value(a[1], b[1])
                                for a, b in zip(old_snapshot[0], new_snapshot[0])))
        snapshots_match = (checks_match and old_snapshot[1:] == new_snapshot[1:])
        return (snapshots_match and mapped_sheets['check'] == 'Check' and comparison_ok,
                {'snapshots_match': snapshots_match,
                 'selfcheck_check_sheet': mapped_sheets['check'],
                 'comparison_sheets': comparison_ok})

    safe('Comparison and self-check resolve localized metadata and legacy Ukrainian workbooks',
         compare_new_and_legacy_results)

    def machine_json_keeps_stable_ids_and_localizes_display():
        from engine import variants

        settings = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
        params = E.resolve_parameters({}, settings)
        rule_rows = E.rules_json(E.rules(params, settings, locale='en'), 'en')
        scenario = {
            'no': 1, 'name': 'Основний результат', 'kind': 'main', 'apply': {'TolerancePlusPct': 10},
            's': {'types': 1, 'good': 10, 'viol': 0}, 'proven': True, 'grade': 'найкращий (Парето)',
            'expected': '', 'concl': 'основний результат', 'note': '', 'changed': 'без змін',
        }
        variant_rows = variants.to_json({'rows': [scenario]}, locale='en')
        display = E.summary_json_display(
            'en', 'Є порушення', 'OR-Tools CP-SAT',
            [('1 Читання входу і норм', 1.2, 20)], variant_rows,
        )
        ok = (
            all(row['rule_id'].startswith('rule.') and row['locale'] == 'en'
                and row['display']['label'] == row['rule_label']
                and row['display']['description'] == row['plain_language']
                for row in rule_rows)
            and variant_rows[0]['kind'] == 'main'
            and variant_rows[0]['name'] == 'Основний результат'
            and variant_rows[0]['display']['name'] == 'Main result'
            and variant_rows[0]['display']['grade'] == 'best (Pareto)'
            and variant_rows[0]['display']['conclusion'] == 'main plan'
            and display['timing_top'] == [
                {'stage_id': 'input_and_norms', 'stage': 'Input and norms', 'seconds': 1.2}
            ]
            and display['top_variants'][0]['name'] == 'Main result'
        )
        return ok, {'rule_json_rows': len(rule_rows), 'variant_display': variant_rows[0]['display'],
                    'localized_timing': display['timing_top']}

    safe('JSON keeps stable machine IDs and exposes localized display fields',
         machine_json_keeps_stable_ids_and_localizes_display)

    def english_pdf_smoke():
        from engine import pdf_export
        from reportlab.pdfbase.ttfonts import TTFont

        part = {
            'PartName': 'Sample part', 'No': 1, 'Code': None, 'NewItem': None,
            'Colors': set(), 'ColorLabels': {}, 'Foil': None, '_Mat': None,
            'Embossing': None, 'Debossing': None, 'Lacquer_VD': None,
            'Lacquer_VD2': None, 'Lacquer_UF': None, 'HasBack': False, 'BackColors': set(),
            'BackVD': None, 'BackVD2': None, 'BackUF': None,
        }
        layout = {
            'SheetTypeID': 'T1', 'NumSheets': 1, 'Rotated': False,
            'Flows': [['Sample part']], 'Counts': {'Sample part': 1},
            'ColorCount': 0, 'Empty': 0,
        }
        font = TTFont('I18nCheckFont', str(root / 'templates' / 'fonts' / 'DejaVuSans.ttf'))
        required_glyphs = set('English Українська ҐґІіЇїЄє') | set('×→↓—«»“”’№○')
        missing_glyphs = sorted(char for char in required_glyphs
                                if ord(char) not in font.face.charWidths)
        pdfs = {}
        for locale in ('uk', 'en'):
            destination = tmp / f'schemes_{locale}.pdf'
            pdf_export.export([layout], {'Sample part': part},
                              {'LongSide': 1, 'ShortSide': 1}, destination, locale=locale)
            pdfs[locale] = destination.read_bytes()
        unsupported_part = dict(part, PartName='Sample\U0010ffff')
        unsupported_layout = dict(
            layout, Flows=[['Sample\U0010ffff']], Counts={'Sample\U0010ffff': 1}
        )
        missing_glyph_rejected = False
        try:
            pdf_export.export(
                [unsupported_layout], {'Sample\U0010ffff': unsupported_part},
                {'LongSide': 1, 'ShortSide': 1}, tmp / 'unsupported_glyph.pdf', locale='en',
            )
        except ValueError as exc:
            missing_glyph_rejected = 'does not cover' in str(exc)
        abbreviations = translate_schema_abbreviations(
            'en', 'Ф: silver\nК: emboss\nДеб: deboss\nВД 1: gloss\nУФ: matte\nЗв: back\nP: 186'
        )
        prefixes_ok = all(prefix in abbreviations for prefix in (
            'HF:', 'EMB:', 'DEB:', 'AQ pass 1:', 'UV:', 'BACK:', 'PMS:'
        ))
        pdfs_ok = all(data.startswith(b'%PDF-') and len(data) > 1000
                      for data in pdfs.values())
        return not missing_glyphs and pdfs_ok and prefixes_ok and missing_glyph_rejected, {
            'bytes_by_locale': {locale: len(data) for locale, data in pdfs.items()},
            'missing_glyphs': missing_glyphs,
            'unsupported_glyph_rejected': missing_glyph_rejected,
        }

    safe('PDF export completes with English catalog and bundled font',
         english_pdf_smoke)

    def all_shipped_locales():
        """v3.9.0: усі пакети locales/*.json завантажуються й проходять валідатор; множина за CLDR; унікальні назви
        листів і колонок; PDF створюється (RTL і кирилиця в даних клієнта — теж); RTL-мови розпізнаються."""
        from babel import Locale
        from engine import pdf_export
        from engine.i18n_keys import is_rtl, load_locale_catalog, pdf_locale
        from engine.i18n_keys import _fallback_chain  # noqa: F401  (ланцюжок fallback доступний)

        codes = sorted(p.stem for p in (root / 'locales').glob('*.json'))
        loaded = {c for _, c in available_locales()}
        problems = []
        if set(codes) != loaded:
            problems.append(('not loaded', sorted(set(codes) - loaded)))
        part = {
            'PartName': 'SHE Тест Blue 10 LB', 'No': 1, 'Code': '0012', 'NewItem': '500', 'Colors': {'Cyan', 'Black'},
            'ColorLabels': {'Cyan': 'Cyan', 'Black': 'Black'}, 'Foil': 'Срібний __/__', '_Mat': 'silver', 'Embossing': 'CCR', 'Debossing': None,
            'Lacquer_VD': 'ВД глянець', 'Lacquer_VD2': None, 'Lacquer_UF': 'UV', 'HasBack': True,
            'BackColors': {'Black'}, 'BackVD': None, 'BackVD2': None, 'BackUF': None,
        }
        layout = {'SheetTypeID': 'T1', 'NumSheets': 10, 'Rotated': False, 'Flows': [['SHE Тест Blue 10 LB']],
                  'Counts': {'SHE Тест Blue 10 LB': 1}, 'ColorCount': 4, 'Empty': 0}
        for code in codes:
            try:
                cat = load_locale_catalog(code)
                expected = set(Locale.parse(code.replace('-', '_')).plural_form.tags) | {'other'}
                if any(set(f) != expected for f in cat['plural_forms'].values()):
                    problems.append((code, 'plural categories'))
                for section in ('sheets', 'columns'):
                    labels = [v.strip().casefold() for k, v in localized_sheets(code).items()] if section == 'sheets' \
                        else None
                    if labels and len(set(labels)) != len(labels):
                        problems.append((code, 'duplicate sheet names'))
                for font in {f for f in cat['pdf_fonts'].values()}:
                    if not (root / 'templates' / 'fonts' / font).is_file():
                        problems.append((code, f'missing font {font}'))
                out = tmp / f'all_{code}.pdf'
                pdf_export.export([layout], {'SHE Тест Blue 10 LB': part}, {'LongSide': 1, 'ShortSide': 1}, out, locale=code)
                if not out.read_bytes().startswith(b'%PDF-'):
                    problems.append((code, 'pdf'))
                if is_rtl(code) != (code in {'ar', 'he', 'fa', 'ur'}):
                    problems.append((code, 'rtl flag'))
                if code in {'hi', 'mr', 'bn', 'te', 'ta', 'th', 'ur'} and pdf_locale(code) != code:
                    problems.append((code, 'v3.9.6: PDF must be in its own language (HarfBuzz shaping / Naskh font)'))
                if code in {'hi', 'mr', 'bn', 'te', 'ta', 'th'} and not cat.get('pdf_shaping_font'):
                    problems.append((code, 'pdf_shaping_font missing'))
            except Exception as exc:  # noqa: BLE001
                problems.append((code, f'{type(exc).__name__}: {exc}'))
        return not problems, {'locales': len(codes), 'problems': problems[:8]}

    safe('All shipped locale packages: load, CLDR plurals, unique sheet names, PDF (incl. RTL and Cyrillic data)',
         all_shipped_locales)

    def locales_produce_identical_distribution_matrix():
        from engine import compare, selfcheck

        source = tmp / 'matrix_input.xlsx'
        source_wb = Workbook()
        source_ws = source_wb.active
        source_ws.title = 'Parts'
        keys = list(E.TEMPLATE_FIELDS)
        source_ws.append([
            localized_columns('uk').get(key, E.COLUMN_DEFAULTS[key])
            for key in keys
        ])
        for name, qty in (('Matrix sample A', 1002), ('Matrix sample B', 1200)):
            row = {
                'PartName': name, 'RequiredQty': qty, 'Colors': 'Cyan; Magenta',
                'Lacquer_VD': 'ВД лак матовий', 'Lacquer_VD2': 'ВД лак глянцевий',
            }
            source_ws.append([row.get(key) for key in keys])
        source_wb.save(source)
        source_wb.close()

        base = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
        base['parameters'] = dict(
            E.DEFAULTS, LongSide=3, ShortSide=2, MinSheetsPerType=1,
            TolerancePlusPct=0, ToleranceMinusPct=0, TolPartsMax=0,
            UseMakereadyNorms='no',
        )
        base['solver'] = dict(base.get('solver') or {}, enabled=False,
                              price_table=False, alt_count=0,
                              blockers_enabled='no', lns_time_sec=0)
        base['scenarios'] = False
        base['export_pdf'] = False

        snapshots = {}
        comparison_snapshots = {}
        parsed_inputs = {}
        selfcheck_results = {}
        rule_rows_en = []
        input_digest = hashlib.sha256(source.read_bytes()).hexdigest()
        for locale in ('uk', 'en'):
            settings = json.loads(json.dumps(base))
            settings['locale'] = locale
            parts, params, issues = E.read_input(source, settings)
            parsed_inputs[locale] = (parts, params, issues)
            params['_Norms'] = None
            types, info, problems = E.compute_plan(parts, params, settings)
            info.update({
                'solver_cfg': E.solver_config(settings),
                'versions': 'i18n test',
                'input_hash': input_digest,
                'elapsed': 0,
                'blocking': [],
                'price': [],
                'alternatives': [],
                'blockers': [],
                'alt_requested': False,
            })
            # v3.8.1 pipeline (run_processing): self-check on the canonical copy,
            # then the same layouts are written with the run-locale labels.
            snapshot = json.loads(json.dumps([problems, issues]))
            result_wb, _, _, _ = E.build_workbook(
                parts, params, [dict(t) for t in types], info, problems, issues, None, locale='uk'
            )
            E.add_rules_sheet(result_wb, E.rules(params, settings, locale='uk'), locale='uk')
            E.add_i18n_metadata(result_wb, 'uk')
            result_path = tmp / f'matrix_{locale}.xlsx'
            result_wb.save(result_path)
            result_wb.close()
            check_rows = selfcheck.run(
                str(result_path), str(source), None, params, settings, input_hash=input_digest
            )
            selfcheck_results[locale] = [row for row in check_rows if row[2] != 'OK']
            if locale != 'uk':
                result_wb, _, _, _ = E.build_workbook(
                    parts, params, [dict(t) for t in types], info, snapshot[0], snapshot[1], None,
                    locale=locale
                )
                E.add_rules_sheet(result_wb, E.rules(params, settings, locale=locale), locale=locale)
                E.add_i18n_metadata(result_wb, locale)
                result_wb.save(result_path)
                result_wb.close()
            E.localize_result_workbook(result_path, locale)

            report = load_workbook(result_path, data_only=True)
            try:
                matrix = report[localized_sheets(locale)['matrix']]
                table = list(matrix.iter_rows(values_only=True))
                comparison_snapshots[locale] = compare._read(result_path)
                snapshots[locale] = (
                    tuple(table[0][2:]),
                    tuple(tuple(row) for row in table[1:]),
                )
                if locale == 'en':
                    rules_ws = report[localized_sheets(locale)['rules']]
                    rule_rows_en = list(rules_ws.iter_rows(min_row=2, values_only=True))
            finally:
                report.close()

        inputs_match = (parsed_inputs['uk'] == parsed_inputs['en'])
        matrix_match = snapshots['uk'] == snapshots['en']
        comparisons_match = True
        old_check, old_parts, old_layouts = comparison_snapshots['uk']
        new_check, new_parts, new_layouts = comparison_snapshots['en']
        comparisons_match = (
            len(old_check) == len(new_check)
            and all(compare._same_value(a[1], b[1]) for a, b in zip(old_check, new_check))
            and old_parts.keys() == new_parts.keys()
            and all(all(compare._same_value(old_parts[name][key], new_parts[name][key])
                        for key in old_parts[name]) for name in old_parts)
            and old_layouts == new_layouts
        )
        selfchecks_pass = all(not failures for failures in selfcheck_results.values())
        comparison_diff = {}
        if not comparisons_match:
            for label, a, b in zip(('check', 'parts', 'layouts'), comparison_snapshots['uk'],
                                   comparison_snapshots['en']):
                if a != b:
                    if isinstance(a, dict) and isinstance(b, dict):
                        keys = list(dict.fromkeys(list(a) + list(b)))
                        comparison_diff[label] = [
                            (key, a.get(key), b.get(key)) for key in keys
                            if not compare._same_value(a.get(key), b.get(key))
                        ][:4]
                    else:
                        comparison_diff[label] = (a[:3], b[:3])
                    break
        expected_rules = len(E.SPECS)
        rule_texts_localized = (
            len(rule_rows_en) == expected_rules
            and all(row[0] and row[2] for row in rule_rows_en)
            and all(not re.search(r'[\u0400-\u04FF]', str(cell or ''))
                    for row in rule_rows_en for cell in row[:4])
            and all(row[2] == item['plain_language']
                    for row, item in zip(rule_rows_en, E.rules(
                        params, settings, locale='en')))
        )
        return (inputs_match and matrix_match and comparisons_match and selfchecks_pass and rule_texts_localized,
                {'inputs_match': inputs_match, 'matrix_match': matrix_match,
                 'comparisons_match': comparisons_match, 'selfchecks_pass': selfchecks_pass,
                 'comparison_diff': comparison_diff,
                 'check_value_differences': [
                     (i, a, b) for i, (a, b) in enumerate(zip(old_check, new_check))
                     if not compare._same_value(a[1], b[1])
                 ][:5],
                 'selfcheck_failures': {
                     locale: [(row[0], row[3]) for row in failures[:6]]
                     for locale, failures in selfcheck_results.items()
                 },
                 'matrix_rows': len(snapshots['en'][1]),
                 'english_rule_descriptions': len(rule_rows_en)})

    safe('Stage 7: Ukrainian and English runs produce the same distribution matrix',
         locales_produce_identical_distribution_matrix)

    def removed_locale_ru():
        """v3.9.3: пакет ru видалено; відсутній пакет у збереженому налаштуванні не валить розрахунок (береться uk)."""
        codes = sorted(code for _, code in available_locales())
        no_files = not (root / 'locales' / 'ru.json').exists() and not (root / 'locales_src' / 'ru.txt').exists()
        fallback = (E._available_locale_or_default('ru') == 'uk' and E._available_locale_or_default(None) == 'uk'
                    and E._available_locale_or_default('es-419') == 'es-419'
                    and E._available_locale_or_default('zh-Hant') == 'zh-hant')
        return (no_files and 'ru' not in codes and len(codes) == 42 and fallback,
                {'locales': len(codes), 'ru_in_list': 'ru' in codes, 'files_removed': no_files, 'fallback_ok': fallback})

    safe('Stage 3.9.3: locale ru removed, 42 packages, a missing locale falls back to uk', removed_locale_ru)


    def shaped_pdf_scripts():
        """v3.9.6: PDF схем hi, mr, bn, te, ta, th — власною мовою зі шейпінгом HarfBuzz (кон'юнкти, матри, тайські знаки), ur — зі шрифтом Naskh;
        усі символи пакета покриті шрифтами; відсутність uharfbuzz/шрифту → PDF англійською, а не збій розрахунку."""
        import json
        from engine import pdf_export, shaping
        from engine.i18n_keys import load_locale_catalog, pdf_locale
        from fontTools.ttLib import TTFont as FT
        fonts_dir = root / 'templates' / 'fonts'
        ok_self, self_text = shaping.self_test(fonts_dir)
        part = {'PartName': 'SHE Test Blue 10 LB', 'No': 1, 'Code': '0012', 'NewItem': '500', 'Colors': {'Cyan', 'Black'},
                'ColorLabels': {'Cyan': 'Cyan', 'Black': 'Black'}, 'Foil': 'Silver __/__', '_Mat': 'silver', 'Embossing': 'CCR',
                'Debossing': None, 'Lacquer_VD': None, 'Lacquer_VD2': None, 'Lacquer_UF': 'UV', 'HasBack': True,
                'BackColors': {'Black'}, 'BackVD': None, 'BackVD2': None, 'BackUF': None}
        layout = {'SheetTypeID': 'T1', 'NumSheets': 10, 'Rotated': False, 'Flows': [['SHE Test Blue 10 LB']],
                  'Counts': {'SHE Test Blue 10 LB': 1}, 'ColorCount': 4, 'Empty': 0}
        problems, fonts_used = [], {}
        for code in ('hi', 'mr', 'bn', 'te', 'ta', 'th', 'ur'):
            cat = load_locale_catalog(code)
            if pdf_locale(code) != code:
                problems.append((code, 'pdf_locale'))
            out = tmp / f'shaped_{code}.pdf'
            pdf_export.export([layout], {'SHE Test Blue 10 LB': part}, {'LongSide': 1, 'ShortSide': 1}, out, locale=code)
            data = out.read_bytes()
            fonts_used[code] = (b'PPSSh' in data) if cat.get('pdf_shaping_font') else (b'NotoNaskhArabic' in data)
            if not fonts_used[code]:
                problems.append((code, 'font not embedded'))
            if cat.get('pdf_shaping_font'):
                cmap = set(FT(str(fonts_dir / cat['pdf_shaping_font'])).getBestCmap())
                dj = set(FT(str(fonts_dir / 'DejaVuSans.ttf')).getBestCmap())
                chars = set()
                for sec in ('pdf', 'excel_text', 'pdf_text_fragments', 'sheets', 'columns', 'schema_abbreviations',
                            'foil_material_labels', 'common_text'):
                    chars.update(json.dumps(cat.get(sec, {}), ensure_ascii=False))
                lost = sorted(ch for ch in chars if ord(ch) > 0x7F and not ch.isspace() and ord(ch) not in cmap
                              and ord(ch) not in dj and ch not in '\u200c\u200d')
                if lost:
                    problems.append((code, 'glyphs', lost[:6]))
        # без uharfbuzz/шрифту — англійські підписи, не помилка
        saved = shaping._import_deps
        shaping._import_deps = lambda: (_ for _ in ()).throw(shaping.ShapingUnavailable('simulated'))
        try:
            fb = tmp / 'shaped_fallback_mr.pdf'
            pdf_export.export([layout], {'SHE Test Blue 10 LB': part}, {'LongSide': 1, 'ShortSide': 1}, fb, locale='mr')
            fallback_ok = fb.read_bytes().startswith(b'%PDF-')
        finally:
            shaping._import_deps = saved
        return (ok_self and not problems and fallback_ok,
                {'self_test': ok_self, 'problems': problems[:6], 'fonts': fonts_used, 'fallback_ok': fallback_ok})

    safe('Stage 3.9.6: PDF in hi, mr, bn, te, ta, th (HarfBuzz) and ur (Naskh); all glyphs covered; fallback to English', shaped_pdf_scripts)

    def no_russian_keywords():
        """v3.9.6: російські слова прибрано з довідника кольорів (settings.json, DEFAULT_MATERIALS) і з документації/шаблону."""
        import re
        s = json.loads((root / 'settings.json').read_text(encoding='utf-8'))
        pat = re.compile('[ыэъё]|серебр|алюмин|красн|желт|черн|бел$|розов|фиолет')
        words = [w for ws in s['foil_materials'].values() for w in ws]
        hits = [w for w in words if pat.search(w)]
        same = E.DEFAULT_MATERIALS == s['foil_materials']
        return not hits and same, {'russian_words': hits[:5], 'defaults_equal_settings': same}

    safe('Stage 3.9.6: no Russian keywords in the foil dictionary', no_russian_keywords)

    def full_translation_ko_id_ms():
        """v3.9.7–3.9.8: ko, id, ms, vi, fil — власні переклади рівнів 2–5, збіг плейсхолдерів, без кирилиці у значеннях, ключові слова лаку."""
        en_cat = json.loads((root / 'locales' / 'en.json').read_text(encoding='utf-8'))
        sections = ('ui_text', 'excel_text', 'rule_descriptions', 'template_text', 'template_column_guide')
        detail, ok = {}, True
        for code in ('ko', 'id', 'ms', 'vi', 'fil'):
            cat = json.loads((root / 'locales' / f'{code}.json').read_text(encoding='utf-8'))
            problems = []
            for sec in sections:
                ref = en_cat.get(sec) or {}
                own = cat.get(sec) or {}
                share = sum(1 for key in ref if key in own) / max(1, len(ref))
                if share < 0.95:
                    problems.append(f'{sec}: власних {share:.0%}')
                for key, value in own.items():
                    texts = value if isinstance(value, list) else [value]
                    eng = ref.get(key)
                    eng_list = eng if isinstance(eng, list) else [eng]
                    for pos, text in enumerate(texts):
                        if not isinstance(text, str):
                            continue
                        if re.search(r'[\u0400-\u04ff]', text):
                            problems.append(f'{sec}/{key[:30]}: кирилиця')
                        if pos < len(eng_list) and isinstance(eng_list[pos], str) \
                                and sorted(re.findall(r'\{[^{}]*\}', text)) != sorted(re.findall(r'\{[^{}]*\}', eng_list[pos])):
                            problems.append(f'{sec}/{key[:30]}: плейсхолдери')
            keywords = (cat.get('input_keywords') or {}).get('lacquer') or []
            if len(keywords) < 8:
                problems.append(f'ключових слів лаку: {len(keywords)}')
            detail[code] = problems[:5]
            ok = ok and not problems
        return ok, detail

    safe('Stage 3.9.8: ko, id, ms, vi, fil — full translation of levels 2-5, placeholders, no Cyrillic, lacquer keywords',
         full_translation_ko_id_ms)

    return out


if __name__ == '__main__':
    ROOT = Path(__file__).resolve().parents[1]
    T = Path(tempfile.mkdtemp(prefix='pps_i18n6_'))
    try:
        results = run_all(ROOT, T)
    finally:
        shutil.rmtree(T, ignore_errors=True)
    failures = [row for row in results if not row[2]]
    for area, name, ok, detail in results:
        print(('OK      ' if ok else 'ПОМИЛКА ') + name + ('' if ok else ' | ' + detail))
    print(f'Усього: {len(results)}, OK: {len(results) - len(failures)}, ПОМИЛКА: {len(failures)}')
    sys.exit(1 if failures else 0)

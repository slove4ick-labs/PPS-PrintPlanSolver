"""Thin static bridge between GUI and engine (no business logic here)."""
from engine.processor import (run_processing, read_input, rules, rule_text, project_root, default_settings, migrate,
                              ProcessingError, DEFAULTS, PCT_KEYS, VERSION, SOLVER_LIMITS, SOLVER_DEFAULTS, SOLVER_EXTRA,
                              solver_config, check_gui_parameters, INT_KEYS, SOLVER_FLAGS, CALC_MODES,
                              MODE_PRESETS, MODE_TIPS, recommended_mode, option_conflicts)
from engine.rule_catalog import PARAM_LABELS
from engine.precheck import check_input, part_names, part_items
from engine.compare import compare_results
from engine.variants import apply_overrides
from engine.pool import cache_clear
from engine.input_template import build_template as build_input_template
from engine.i18n_keys import available_locales

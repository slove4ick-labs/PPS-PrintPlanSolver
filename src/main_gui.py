"""Thin PySide6 GUI. Business rules live only in engine/processor.py."""
from pathlib import Path
import sys, json, traceback, time, logging, os, shutil, subprocess, tempfile
import multiprocessing

if __name__ == '__main__':
    # EXE: a spawned calculation process must not open a second window; must run before heavy imports
    multiprocessing.freeze_support()

if not getattr(sys, 'frozen', False):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

if __name__ == '__main__' and '--check-solvers' in sys.argv:
    # v3.0.7: перевірка зібраного EXE (tools/build_exe.py): OR-Tools CP-SAT і PuLP мають імпортуватися. Без вікна.
    _root = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parents[1]
    try:
        from engine import cpsat_solver, exact_solver
        _ok = cpsat_solver.available() and bool(exact_solver.backends())      # v3.0.8: CP-SAT + хоча б один MILP
        _txt = (f'cpsat={cpsat_solver.available()} milp={exact_solver.backends()} '
                f'status={exact_solver.backend_status()} cpsat_error={cpsat_solver.import_error()}')
    except Exception as _e:                      # noqa: BLE001 — будь-яка помилка імпорту = збірка неповна
        _ok, _txt = False, f'{type(_e).__name__}: {_e}'
    (_root / 'logs').mkdir(exist_ok=True)
    (_root / 'logs' / 'solver_check.txt').write_text(_txt, encoding='utf-8')
    raise SystemExit(0 if _ok else 3)


if __name__ == '__main__' and '--check-pdf-shaping' in sys.argv:
    # v3.9.6: перевірка зібраного EXE: HarfBuzz-шейпінг PDF (hi, mr, bn, te, ta, th) мусить працювати. Без вікна.
    _root = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parents[1]
    try:
        from engine.shaping import self_test
        _ok, _txt = self_test(_root / 'templates' / 'fonts')
    except Exception as _e:                      # noqa: BLE001
        _ok, _txt = False, f'{type(_e).__name__}: {_e}'
    (_root / 'logs').mkdir(exist_ok=True)
    (_root / 'logs' / 'shaping_check.txt').write_text(_txt, encoding='utf-8')
    raise SystemExit(0 if _ok else 4)


def _excepthook(kind, value, tb):
    root = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parents[1]
    try:
        (root / 'logs').mkdir(exist_ok=True)
        (root / 'logs' / 'gui_startup_error.log').write_text(''.join(traceback.format_exception(kind, value, tb)),
                                                             encoding='utf-8')
    finally:
        sys.__excepthook__(kind, value, tb)


sys.excepthook = _excepthook

from src.engine_adapter import (read_input, rules, rule_text, project_root, default_settings, migrate, DEFAULTS,  # noqa: E402
                                PCT_KEYS, PARAM_LABELS, VERSION, SOLVER_LIMITS, SOLVER_DEFAULTS, SOLVER_EXTRA,
                                solver_config, check_gui_parameters, INT_KEYS, check_input, compare_results,
                                apply_overrides, part_names, part_items, SOLVER_FLAGS, cache_clear, CALC_MODES, MODE_PRESETS,
                                MODE_TIPS, recommended_mode, option_conflicts, build_input_template, available_locales)
from src import ui_theme as UI  # noqa: E402  (v3.4.0: масштаб і тема інтерфейсу; чистий Python)
from PySide6.QtCore import (QUrl, QRegularExpression, Qt, QEvent, QTimer, QObject, QRunnable,  # noqa: E402
                            QThreadPool, Signal, Slot)
from PySide6.QtGui import (QDesktopServices, QRegularExpressionValidator, QFont, QFontDatabase,  # noqa: E402
                           QGuiApplication, QKeySequence, QShortcut, QTextCursor, QTextCharFormat, QTextFormat)
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QFormLayout,  # noqa: E402
                               QTabWidget, QScrollArea, QLineEdit, QPushButton, QFileDialog, QProgressBar,
                               QPlainTextEdit, QMessageBox, QDialog, QLabel, QComboBox, QCheckBox, QTableWidget,
                               QTableWidgetItem, QAbstractItemView, QHeaderView, QListWidget, QListWidgetItem,
                               QFrame, QStackedWidget, QTextBrowser, QButtonGroup, QSizePolicy, QGridLayout)
from src.worker import Worker  # noqa: E402
from engine.i18n_keys import (
    YES, NO,
    EMB_SAME, EMB_ONE, EMB_ANY,
    DEB_SAME, DEB_MIX,
    FC_ONE, FC_PLAIN, FC_MIXED, FC_ANY,
    CALC_LIGHT, CALC_MEDIUM, CALC_HEAVY, CALC_MANUAL,
    CALC_LABELS_UK, normalize_calc_mode, translate_text, is_rtl,
)
from engine.updates import get_available_update, download_update as stage_update_package


class LocalizedPlainTextEdit(QPlainTextEdit):
    """A log view that keeps source messages so language switches are reversible."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._source_lines = []
        self._translate = lambda text: text

    def set_translator(self, translator):
        self._translate = translator
        self._render_source_lines()

    def appendPlainText(self, text):
        self._source_lines.append(str(text))
        self._render_source_lines()

    def set_source_text(self, text):
        self._source_lines = str(text).splitlines()
        self._render_source_lines()

    def _render_source_lines(self):
        bar = self.verticalScrollBar()
        was_at_bottom = bar.value() >= bar.maximum()
        old_value = bar.value()
        rendered = '\n'.join(self._translate(line) for line in self._source_lines)
        super().setPlainText(rendered)
        bar.setValue(bar.maximum() if was_at_bottom else min(old_value, bar.maximum()))


class UpdateJobSignals(QObject):
    done = Signal(object)
    failed = Signal(str)
    finished = Signal()


class UpdateJob(QRunnable):
    def __init__(self, operation):
        super().__init__()
        self.operation = operation
        self.signals = UpdateJobSignals()

    @Slot()
    def run(self):
        try:
            self.signals.done.emit(self.operation())
        except Exception as exc:
            logging.getLogger(__name__).exception('Помилка автооновлення')
            self.signals.failed.emit(str(exc))
        finally:
            self.signals.finished.emit()


GROUPS = {
    'Аркуш': ['LongSide', 'ShortSide', 'MinSheetsPerType', 'MaxTypesPerPart', 'AllowPartialSheet'],
    'Фарби і лаки': ['MaxColorsPerSheet', 'CMYKPantoneMix', 'UFNoneMix', 'BackNoneMix', 'VDSeparateMix'],
    'Фольга і тиснення': ['FoilNoneMix', 'FoilMaterialMix', 'FoilClicheMix', 'BuyFoilCliches', 'EmbossMode', 'BuyEmbossCliches',
                          'DebossMode'],
    'Тираж, допуск, приладка': ['UseMakereadyNorms', 'TolerancePlusPct', 'ToleranceMinusPct', 'TolPartsMax', 'StockEnabled'],
}
MIX = [('Дозволено', YES), ('Заборонено', NO)]
RX_INT = r'\d{0,7}'
RX_PCT = r'\d{0,9}([.,]\d{0,4})?\s?%?'      # v3.1.0: до 999 999 999 %
RX_SEC = r'\d{0,4}([.,]\d{0,2})?\s?[сcs]?'
EMB = [('Тільки однорідний аркуш', EMB_SAME), ('Один елемент + без конгреву', EMB_ONE),
       ('Будь-який мікс', EMB_ANY)]
DEB = [('Тільки однорідний аркуш', DEB_SAME), ('Разом із деталями без Debossing', DEB_MIX)]
FCL = [('У стовпці лише один елемент', FC_ONE), ('Один елемент і деталі без фольги', FC_PLAIN),
       ('Різні елементи фольги, крім деталей без фольги', FC_MIXED),
       ('Різні елементи фольги + елементи без фольги', FC_ANY)]
CHOICES = {'CMYKPantoneMix': MIX, 'UFNoneMix': MIX, 'BackNoneMix': MIX, 'VDSeparateMix': MIX,
           'FoilNoneMix': MIX, 'FoilMaterialMix': MIX, 'FoilClicheMix': FCL,
           'EmbossMode': EMB, 'DebossMode': DEB, 'UseMakereadyNorms': [('Так', YES), ('Ні', NO)],
           'BuyFoilCliches': [('Ні', NO), ('Так', YES)], 'BuyEmbossCliches': [('Ні', NO), ('Так', YES)],
           'AllowPartialSheet': [('Ні', NO), ('Так', YES)],
           'StockEnabled': [('Ні', NO), ('Так', YES)]}
TIPS = {
    'MaxColorsPerSheet': 'Від 1 до 7: на аркуші не може бути більше 7 фарб (+ окрема секція лаку ВД).',
    'TolerancePlusPct': 'Завжди у відсотках: 15 або 15% = 15 %; 0,5 = 0,5 %. До 999999999 % (фактично без обмеження).',
    'ToleranceMinusPct': 'Завжди у відсотках. 0 = недодрук заборонено; 100 і більше — недодрук до 1 шт (деталь не може бути 0 шт).',
    'CMYKPantoneMix': 'Деталі лише з CMYK разом із деталями з Pantone.',
    'UFNoneMix': 'Колонка Lacquer_UF. Два різні УФ-лаки на аркуші заборонені завжди.',
    'FoilNoneMix': 'Колонка «Колір фольги» (або стара Foil). Рівень АРКУША: Дозволено — на аркуші деталі з фольгою і без; Заборонено — аркуш лише з '
                   'фольгою або лише без неї.\nЯк деталі без фольги стоять у стовпцях — задає «Елементи фольги в одному потоці».',
    'FoilMaterialMix': 'Матеріал фольги — колонка «Колір фольги», нормалізується за довідником (Срібний / Silver → срібна). '
                       'В одному потоці завжди один матеріал.',
    'FoilClicheMix': 'Потік = стовпець по ширшій стороні. Різні кольори в одному стовпці — заборонено завжди.\n'
                     '«У стовпці лише один елемент» — тільки той самий елемент.\n'
                     '«Один елемент і деталі без фольги» — один елемент, решта — деталі без фольги.\n'
                     '«Різні елементи фольги, крім деталей без фольги» — різні елементи, але без деталей без фольги.\n'
                     '«Різні елементи фольги + елементи без фольги» (стандартно) — усе разом.\n'
                     'Якщо кліше замало на повний стовпець (перший і третій режими) — потрібна закупівля кліше або неповний аркуш.',
    'EmbossMode': 'Колонка Embossing. Однорідний: усі з одним кліше або всі без; Один елемент + без конгреву '
                  '; Будь-який мікс (стандартно): різні кліше і деталі без конгреву.',
    'UseMakereadyNorms': 'Норми з файла норм приладки: % від тиражу типу за кроком тиражу і колірністю.',
    'TolPartsMax': 'Допуск угору / униз діє не більше ніж для стількох деталей на все замовлення; усі інші друкуються '
                   'ТОЧНО в замовлену кількість. Програма сама вибирає, яким деталям дати допуск.',
    'BackNoneMix': 'Колонки Colors / ВД лак 1-ий прогін / ВД-лак 2-ий прогін / Lacquer_UF: після «+» — зворот. Дозволено (стандартно): деталі зі '
                   'зворотом разом із деталями без звороту.',
    'VDSeparateMix': 'Мікс деталей із ВД-лаком 2-го прогону та без нього. Заборонено (стандартно): на одному аркуші всі деталі мають 2-й прогін '
                     'з однаковим лаком або всі без нього. Дозволено: лак 2-го прогону може бути лише на частині деталей; '
                     'два різні лаки 2-го прогону все одно несумісні.',
    'DebossMode': 'Колонка Debossing. Однорідний (стандартно): усі з тим самим Debossing або всі без; Разом із деталями '
                  'без Debossing — можна поєднувати.',
    # v3.0.6
    'MaxTypesPerPart': 'На скількох різних типах аркушів (T1, T2, …) може стояти одна й та сама деталь. '
                       '1 — кожна деталь лише на одному типі аркуша; 0 — без обмеження; стандартно 2. '
                       'Критерій комбінування: діє в евристиці, точній моделі, варіантах і самоперевірці (V49).',
    # v3.0.8
    'BuyFoilCliches': 'Ні (стандартно) — діє ліміт колонки «К-сть елементів тиснення фольгою»: деталь займає на аркуші не '
                      'більше позицій, ніж є кліше.\nТак — ліміт не діє (кліше докуповуються); скільки докупити — колонка '
                      '«Докупити кліше» на листі «Підсумок по деталях».\nЧисло в колонці діє лише для деталей з фольгою («Колір фольги» або стара Foil).',
    # v3.10.0
    'BuyEmbossCliches': 'Ні (стандартно) — діє ліміт колонки «К-сть кліше конгреву»: деталь займає на аркуші не більше '
                        'позицій, ніж є кліше конгреву.\nТак — ліміт не діє (кліше докуповуються); скільки докупити — колонка '
                        '«Докупити кліше конгреву» на листі «Підсумок по деталях».\nЧисло в колонці діє лише для деталей з конгревом (Embossing).',
    'AllowPartialSheet': 'Лише для ЗАЛИШКОВОГО аркуша: коли деталь сама не заповнює аркуш (напр. 2 кліше фольги) і без '
                         'неповного аркуша потрібен зайвий тип або порушується допуск.\nТак — дозволено один неповний тип '
                         'аркуша в групі сумісних деталей; порожні позиції мінімізуються («○ порожня позиція» на схемі).\n'
                         'Ні (стандартно) — решту позицій займають інші сумісні деталі за правилами допуску '
                         '(N деталей з допуском і «Деталі на склад»).',
    'StockEnabled': 'Так — вибрані нижче «ходові» деталі можна друкувати понад замовлення без обмеження допуску вгору '
                    '(надлишок — на склад, у N не рахується).\nНі (стандартно) — для всіх деталей діє звичайний допуск.',
}


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.root = project_root()
        for d in ('input', 'output', 'logs', 'docs'):
            (self.root / d).mkdir(exist_ok=True)
        self.settings, self.settings_warning = self._load_settings()
        self.defaults = json.loads(json.dumps(self.settings))       # settings.json — база «Відновити за замовчуванням»
        self.user_path = self.root / 'user_settings.json'
        self.remember, user_warn = self._load_user()
        if user_warn:
            self.settings_warning = (self.settings_warning + '\n' if self.settings_warning else '') + user_warn
        self.worker, self.last_result, self.last_sig = None, '', None
        self._update_job = None
        self._available_update = None
        self._staged_update_package = None
        self._manual_update_check = False
        self._update_show_errors = False
        self._download_after_check = False
        self._install_after_download = False
        self.close_after_cancel = False
        self._px_rules, self._wheel_acc, self._pending_scale, self._in_apply = [], 0, None, False
        self._zoom_timer = QTimer(self)                                # колесо / Ctrl + «+» кілька разів поспіль: один перерахунок
        self._zoom_timer.setSingleShot(True); self._zoom_timer.setInterval(120)
        self._zoom_timer.timeout.connect(self._flush_zoom)
        self.ui_scale, self.ui_theme, self.ui_language = self._load_ui_prefs()
        self.setWindowTitle(f'Калькулятор розкладки • Print Plan Solver {VERSION}')
        self._build_shell()
        self._build_run_tab()
        self._build_params_tab()
        self._build_about_page()
        self.apply_ui(first=True)
        self._localize_widget_tree()
        QApplication.instance().installEventFilter(self)             # Ctrl + колесо миші = масштаб
        self.update_timer = QTimer(self)
        self.update_timer.setInterval(4 * 60 * 60 * 1000)
        self.update_timer.timeout.connect(self.check_for_updates)
        self.update_timer.start()
        QTimer.singleShot(1500, self.check_for_updates)
        if self.settings_warning:
            self.log.appendPlainText(self.settings_warning)
            self._message('warning', self, 'settings.json', self.settings_warning)

    # ---------------- v3.4.0: оболонка, масштаб, тема ----------------
    def _scaled(self, fn):
        """Реєструє правило розміру: fn(масштаб) викликається зараз і при кожній зміні масштабу."""
        self._px_rules.append(fn)
        fn(self.ui_scale)

    def _lay(self, layout, margins=(0, 0, 0, 0), spacing=8):
        def fn(s):
            layout.setContentsMargins(*(UI.px(m, s) for m in margins))
            layout.setSpacing(UI.px(spacing, s))
        self._scaled(fn)
        return layout

    def _max_w(self, widget, base):
        self._scaled(lambda s: widget.setMaximumWidth(UI.px(base, s)))

    def _hint(self, text):
        lb = QLabel(text); lb.setObjectName('hint'); lb.setWordWrap(True)
        return lb

    def _title(self, text, name='h1'):
        lb = QLabel(text); lb.setObjectName(name)
        return lb

    def _card(self):
        card = QFrame(); card.setObjectName('card')
        return card

    def _card_form(self):
        """Картка з формою (QFormLayout): довгі підписи переносяться, поля розтягуються."""
        card = self._card()
        form = QFormLayout(card)
        form.setRowWrapPolicy(QFormLayout.WrapLongRows)
        form.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
        form.setLabelAlignment(Qt.AlignLeft | Qt.AlignVCenter)

        def fn(s):
            form.setContentsMargins(*(UI.px(v, s) for v in (18, 16, 18, 16)))
            form.setHorizontalSpacing(UI.px(18, s))
            form.setVerticalSpacing(UI.px(10, s))
        self._scaled(fn)
        return card, form

    def _wrap_page(self, box):
        """Вміст вкладки параметрів: картка + розтяжка знизу, праворуч місце під смугу прокрутки."""
        w = QWidget()
        lay = QVBoxLayout(w)
        self._lay(lay, (0, 4, 10, 10), 0)
        lay.addWidget(box)
        lay.addStretch(1)
        return w

    def _scroll_page(self, content):
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setFrameShape(QFrame.NoFrame); sc.setWidget(content)
        return sc

    def _build_shell(self):
        """Бічне меню (Розрахунок / Параметри / Що змінено) + керування масштабом і темою."""
        app = QApplication.instance()
        self.base_font = QFont(app.font())
        fam = UI.pick_family(QFontDatabase.families())
        if fam:
            self.base_font.setFamily(fam)
        central = QWidget()
        root = QHBoxLayout(central)
        self._lay(root, (0, 0, 0, 0), 0)
        self.sidebar = QFrame(); self.sidebar.setObjectName('sidebar')
        self._scaled(lambda s: self.sidebar.setFixedWidth(UI.sidebar_width(s, self._screen_width())))
        sl = QVBoxLayout(self.sidebar)
        self._lay(sl, (16, 22, 16, 16), 6)
        brand = QLabel('Print Plan Solver'); brand.setObjectName('brand')
        sub = QLabel(f'Калькулятор розкладки\nверсія {VERSION}'); sub.setObjectName('brandsub')
        sl.addWidget(brand); sl.addWidget(sub)
        gap = QWidget()
        self._scaled(lambda s: gap.setFixedHeight(UI.px(18, s)))
        sl.addWidget(gap)
        self.nav_box = QVBoxLayout()
        self._lay(self.nav_box, (0, 0, 0, 0), 4)
        sl.addLayout(self.nav_box)
        sl.addStretch(1)
        cap = QLabel('Масштаб інтерфейсу'); cap.setObjectName('navcaption'); cap.setWordWrap(True); sl.addWidget(cap)
        zr = QHBoxLayout(); self._lay(zr, (0, 0, 0, 0), 6)
        minus = QPushButton('−'); minus.setObjectName('zoom')
        minus.setToolTip('Зменшити масштаб (Ctrl + −)')
        self.zoom_btn = QPushButton('100%'); self.zoom_btn.setObjectName('zoom')
        self.zoom_btn.setToolTip('Скинути до 100 % (Ctrl + 0). Ctrl + колесо миші — змінити масштаб.\n'
                                 'Масштаб і тема зберігаються, якщо увімкнено «Зберігати мої налаштування».')
        plus = QPushButton('+'); plus.setObjectName('zoom')
        plus.setToolTip('Збільшити масштаб (Ctrl + +)')
        for b in (minus, plus):
            self._scaled(lambda s, b=b: b.setFixedWidth(UI.px(38, s)))
        minus.clicked.connect(lambda: self.zoom(-1))
        plus.clicked.connect(lambda: self.zoom(1))
        self.zoom_btn.clicked.connect(lambda: self.set_ui_scale(UI.DEFAULT_SCALE))
        zr.addWidget(minus); zr.addWidget(self.zoom_btn, 1); zr.addWidget(plus)
        sl.addLayout(zr)
        cap2 = QLabel('Тема'); cap2.setObjectName('navcaption'); sl.addWidget(cap2)
        self.theme_box = QComboBox()
        for t in UI.THEMES:
            self.theme_box.addItem(UI.THEME_LABELS[t], t)
        self.theme_box.setCurrentIndex(max(0, self.theme_box.findData(self.ui_theme)))
        self.theme_box.currentIndexChanged.connect(lambda _=0: self.set_ui_theme(self.theme_box.currentData()))
        sl.addWidget(self.theme_box)
        cap_lang = QLabel('Мова'); cap_lang.setObjectName('navcaption'); sl.addWidget(cap_lang)
        self.language_box = QComboBox()
        for label, code in available_locales():
            self.language_box.addItem(label, code)
        self.language_box.setCurrentIndex(max(0, self.language_box.findData(self.ui_language)))
        self.language_box.currentIndexChanged.connect(lambda _=0: self.set_ui_language(self.language_box.currentData()))
        sl.addWidget(self.language_box)
        self.pages = QStackedWidget()
        self.nav_group, self.nav_buttons = QButtonGroup(self), []
        self.pages.currentChanged.connect(lambda i: self.nav_buttons[i].setChecked(True)
                                          if 0 <= i < len(self.nav_buttons) else None)
        root.addWidget(self.sidebar); root.addWidget(self.pages, 1)
        self.setCentralWidget(central)
        seqs = {}
        for ks, d in ([(k, 1) for k in QKeySequence.keyBindings(QKeySequence.ZoomIn)] + [(QKeySequence('Ctrl+='), 1),
                      (QKeySequence('Ctrl++'), 1)] + [(k, -1) for k in QKeySequence.keyBindings(QKeySequence.ZoomOut)]
                      + [(QKeySequence('Ctrl+-'), -1)]):
            seqs.setdefault(ks.toString(), (ks, d))
        for ks, d in seqs.values():
            QShortcut(ks, self).activated.connect(lambda d=d: self.zoom_soft(d))
        QShortcut(QKeySequence('Ctrl+0'), self).activated.connect(lambda: self.set_ui_scale(UI.DEFAULT_SCALE))
        try:                                                           # Qt ≥ 6.5: зміна системної теми «на льоту»
            QGuiApplication.styleHints().colorSchemeChanged.connect(
                lambda *_: self.apply_ui() if self.ui_theme == 'system' else None)
        except Exception:
            pass

    def _add_page(self, widget, title):
        idx = self.pages.addWidget(widget)
        b = QPushButton(title); b.setObjectName('nav'); b.setCheckable(True); b.setCursor(Qt.PointingHandCursor)
        b.clicked.connect(lambda _=False, i=idx: self.pages.setCurrentIndex(i))
        self.nav_group.addButton(b)
        self.nav_buttons.append(b)
        self.nav_box.addWidget(b)
        if len(self.nav_buttons) == 1:
            b.setChecked(True)
        return idx

    def _build_about_page(self):
        w = QWidget(); w.setObjectName('page')
        lay = QVBoxLayout(w)
        self._lay(lay, (28, 24, 28, 24), 12)
        lay.addWidget(self._title('Що змінено'))
        lay.addWidget(self._hint(f'Print Plan Solver {VERSION}. Повний журнал змін — файл CHANGELOG.md.'))
        self.about = QTextBrowser()
        self.about.setOpenExternalLinks(True)
        cl = self.root / 'CHANGELOG.md'
        self._about_text = cl.read_text(encoding='utf-8') if cl.exists() else VERSION
        self._render_about()
        self.update_button = QPushButton('Перевірити оновлення')
        self.update_button.clicked.connect(lambda _=False: self.check_for_updates(manual=True))
        lay.addWidget(self.update_button)
        lay.addWidget(self.about, 1)
        self._add_page(w, 'Що змінено')

    def _start_update_job(self, operation, on_done, show_errors=False):
        if self._update_job is not None:
            return
        job = UpdateJob(operation)
        self._update_job = job
        self._update_show_errors = show_errors
        job.signals.done.connect(on_done)
        job.signals.failed.connect(self._update_job_failed)
        job.signals.finished.connect(self._update_job_finished)
        self.update_button.setEnabled(False)
        QThreadPool.globalInstance().start(job)

    def _update_job_finished(self):
        self._update_job = None
        self._update_show_errors = False
        self.update_button.setEnabled(True)
        if self._download_after_check:
            self._download_after_check = False
            self.download_available_update()
        elif self._install_after_download:
            self._install_after_download = False
            self.install_staged_update()

    def _write_update_log(self, message):
        log_path = self.root / 'logs' / 'update.log'
        try:
            with log_path.open('a', encoding='utf-8') as stream:
                stream.write(f'{time.strftime("%Y-%m-%d %H:%M:%S")} {message}\n')
        except OSError:
            logging.getLogger(__name__).exception('Не вдалося записати журнал автооновлення')

    def _update_job_failed(self, message):
        self._write_update_log(message)
        if self._update_show_errors:
            self._message('warning', self, 'Автооновлення',
                          self._ui_text('Не вдалося підготувати оновлення:\n\n') + message)
        elif self._manual_update_check:
            self._message('information', self, 'Перевірка оновлень',
                          self._ui_text('Помилка автооновлення') + ':\n\n' + message)
        self._manual_update_check = False

    def check_for_updates(self, manual=False):
        if self._update_job is not None:
            return
        self._manual_update_check = manual
        if not getattr(sys, 'frozen', False):
            if manual:
                self._message('information', self, 'Перевірка оновлень',
                              'Автооновлення доступне у portable EXE-збірці.')
            return
        updates = self.settings.get('updates')
        manifest_path = updates.get('manifest_path', '') if isinstance(updates, dict) else ''
        github_repository = updates.get('github_repository', '') if isinstance(updates, dict) else ''
        if github_repository:
            self._start_update_job(
                lambda: get_available_update(VERSION, github_repository=github_repository),
                self._update_check_finished,
            )
            return
        if not isinstance(manifest_path, str) or not manifest_path.strip():
            if manual:
                self._message('information', self, 'Перевірка оновлень',
                              'Автооновлення вимкнено в налаштуваннях.')
            return
        self._start_update_job(
            lambda: get_available_update(VERSION, manifest_path),
            self._update_check_finished,
        )

    def _update_check_finished(self, update):
        manual = self._manual_update_check
        self._manual_update_check = False
        self._available_update = update
        self._staged_update_package = None
        if update is None:
            if manual:
                self._message('information', self, 'Перевірка оновлень',
                              'У вас установлена актуальна версія.')
            return
        summaries = update.get('summaries') or {}
        summary = summaries.get(self.ui_language)
        if summary is None:
            if self.ui_language == 'en':
                summary = update.get('summary_en', '')
            elif self.ui_language == 'uk':
                summary = update.get('summary', '')
            else:
                summary = ''
        text = (self._ui_text('Доступна нова версія програми.') + f" {update['version']}\n"
                + self._ui_text('Поточна версія:') + f" {VERSION}\n\n"
                + self._ui_text('Зміни:') + f" {summary}\n\n"
                + self._ui_text('Завантажити й установити оновлення зараз? Програма перезапуститься; '
                                'налаштування, шаблони, вхідні/вихідні дані та журнали буде збережено.'))
        answer = self._message(
            'question', self, 'Доступне оновлення', text,
            QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes,
        )
        if answer == QMessageBox.Yes:
            self._download_after_check = True

    def download_available_update(self):
        if self._available_update is None or self._update_job is not None:
            return
        self._start_update_job(
            lambda: stage_update_package(self._available_update),
            self._update_package_ready,
            show_errors=True,
        )

    def _update_package_ready(self, package_path):
        self._staged_update_package = package_path
        self._install_after_download = True

    def install_staged_update(self):
        if self._staged_update_package is None or self._available_update is None:
            return
        if self.worker and self.worker.isRunning():
            self._message('information', self, 'Автооновлення',
                          'Спочатку дочекайтеся завершення розрахунку, а потім установлюйте оновлення.')
            return
        if not getattr(sys, 'frozen', False) or os.name != 'nt':
            self._message('warning', self, 'Автооновлення',
                          'Установлення доступне лише у portable EXE-збірці Windows.')
            return
        install_dir = str(self.root)
        updater_path = self.root / 'PrintPlanSolverUpdater.exe'
        if not updater_path.is_file():
            self._message(
                'warning', self, 'Автооновлення',
                self._ui_text('Не знайдено компонент установлення:\n')
                + f"{updater_path}\n\n"
                + self._ui_text('Потрібно повторно розпакувати повний пакет програми.'),
            )
            return
        launch_path = os.path.abspath(sys.executable)
        if os.path.basename(launch_path).casefold() != 'printplansolver.exe':
            self._message('warning', self, 'Автооновлення',
                          'Не вдалося визначити EXE-файл програми для перезапуску.')
            return
        helper_dir = os.path.join(
            os.environ.get('LOCALAPPDATA', tempfile.gettempdir()),
            'PrintPlanSolver', 'updaters',
        )
        helper_copy = None
        try:
            os.makedirs(helper_dir, exist_ok=True)
            fd, helper_copy = tempfile.mkstemp(prefix='PrintPlanSolverUpdater-', suffix='.exe', dir=helper_dir)
            os.close(fd)
            shutil.copy2(updater_path, helper_copy)
        except OSError as exc:
            if helper_copy and os.path.exists(helper_copy):
                try:
                    os.remove(helper_copy)
                except OSError:
                    logging.getLogger(__name__).exception('Не вдалося прибрати тимчасовий updater')
            self._message('warning', self, 'Автооновлення',
                          self._ui_text('Не вдалося підготувати установник:\n\n') + str(exc))
            return

        args = [
            helper_copy,
            '--pid', str(os.getpid()),
            '--install-dir', install_dir,
            '--package', self._staged_update_package,
            '--sha256', self._available_update['sha256'],
            '--launch', launch_path,
        ]
        flags = getattr(subprocess, 'DETACHED_PROCESS', 0x00000008)
        flags |= getattr(subprocess, 'CREATE_NEW_PROCESS_GROUP', 0x00000200)
        try:
            subprocess.Popen(
                args, cwd=install_dir, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL, close_fds=True, creationflags=flags,
            )
        except OSError as exc:
            if os.path.exists(helper_copy):
                try:
                    os.remove(helper_copy)
                except OSError:
                    logging.getLogger(__name__).exception('Не вдалося прибрати тимчасовий updater')
            self._message('warning', self, 'Автооновлення',
                          self._ui_text('Не вдалося запустити установник:\n\n') + str(exc))
            return
        self.close()

    def _render_about(self):
        """CHANGELOG.md як форматований текст; заголовки зменшені відносно шрифту (масштаб діє і тут)."""
        try:
            self.about.setMarkdown(self._about_text)
            base = UI.font_pt(self.ui_scale)
            cur, blk = QTextCursor(self.about.document()), self.about.document().begin()
            while blk.isValid():
                if blk.blockFormat().headingLevel():
                    cur.setPosition(blk.position())
                    cur.setPosition(blk.position() + max(0, blk.length() - 1), QTextCursor.KeepAnchor)
                    fmt = QTextCharFormat(); fmt.setFontPointSize(round(base * 1.5, 1)); fmt.setFontWeight(QFont.DemiBold)
                    fmt.setProperty(QTextFormat.FontSizeAdjustment, 0)
                    cur.mergeCharFormat(fmt)
                blk = blk.next()
        except Exception:
            self.about.setPlainText(self._about_text)

    @staticmethod
    def _system_dark():
        try:
            return QGuiApplication.styleHints().colorScheme() == Qt.ColorScheme.Dark
        except Exception:
            return False

    def _sync_color_scheme(self):
        """Qt ≥ 6.8: рядок заголовка вікна (Windows 11) і системні діалоги слідують вибраній темі; «Як у системі» —
        повернення до системної схеми. У старіших Qt метод відсутній — нічого не змінюється."""
        try:
            QGuiApplication.styleHints().setColorScheme(
                {'dark': Qt.ColorScheme.Dark, 'light': Qt.ColorScheme.Light}.get(self.ui_theme, Qt.ColorScheme.Unknown))
        except Exception:
            pass

    def apply_ui(self, first=False, old_scale=None):
        """Застосовує масштаб і тему: шрифт, палітра, таблиця стилів, відступи, розмір вікна."""
        if self._in_apply:
            return
        self._in_apply = True
        try:
            self._apply_ui(first, old_scale)
        finally:
            self._in_apply = False

    def _apply_ui(self, first, old_scale):
        app = QApplication.instance()
        self._sync_color_scheme()
        theme = UI.resolve_theme(self.ui_theme, self._system_dark())
        font = QFont(self.base_font)
        font.setPointSizeF(UI.font_pt(self.ui_scale))
        app.setFont(font)
        app.setPalette(UI.make_palette(theme))
        app.setStyleSheet(UI.build_qss(theme, self.ui_scale, icons=UI.make_indicator_icons(theme, self.ui_scale)))
        for fn in self._px_rules:
            fn(self.ui_scale)
        self.zoom_btn.setText(f'{self.ui_scale}%')
        self._render_about()
        self._fit_window(first, old_scale)

    def _screen_width(self):
        r = self._screen_rect()
        return r.width() if r else None

    def _screen_rect(self):
        scr = self.screen() or QApplication.primaryScreen()
        return scr.availableGeometry() if scr else None

    def _fit_window(self, first, old_scale):
        avail, s = self._screen_rect(), self.ui_scale
        if avail is None:
            return
        self.setMinimumSize(min(UI.px(780, s), avail.width()), min(UI.px(540, s), avail.height()))
        if first:
            w, h = UI.px(1180, s), UI.px(900, s)
        elif old_scale and not self.isMaximized():
            w, h = round(self.width() * s / old_scale), round(self.height() * s / old_scale)
        else:
            return
        self.resize(min(w, int(avail.width() * 0.96)), min(h, int(avail.height() * 0.96)))

    def _dlg_size(self, w, h):
        avail, s = self._screen_rect(), self.ui_scale
        w, h = UI.px(w, s), UI.px(h, s)
        if avail is not None:
            w, h = min(w, int(avail.width() * 0.95)), min(h, int(avail.height() * 0.9))
        return w, h

    def set_ui_scale(self, value, save=True):
        new = UI.normalize_scale(value)
        if new == self.ui_scale:
            return
        old, self.ui_scale = self.ui_scale, new
        self.apply_ui(old_scale=old)
        if save:
            self._save_ui_prefs()

    def zoom(self, direction):
        self.set_ui_scale(UI.step_scale(self.ui_scale, direction))

    def zoom_soft(self, direction):
        """Колесо миші / клавіші: кроки накопичуються, інтерфейс перераховується один раз (через 120 мс)."""
        self._pending_scale = UI.step_scale(self._pending_scale or self.ui_scale, direction)
        self.zoom_btn.setText(f'{self._pending_scale}%')
        self._zoom_timer.start()

    def _flush_zoom(self):
        self._zoom_timer.stop()
        target, self._pending_scale = self._pending_scale, None
        if target:
            self.set_ui_scale(target)
        self.zoom_btn.setText(f'{self.ui_scale}%')

    def set_ui_theme(self, theme, save=True):
        new = UI.normalize_theme(theme)
        if new == self.ui_theme:
            return
        self.ui_theme = new
        if self.theme_box.currentData() != new:
            self.theme_box.blockSignals(True); self.theme_box.setCurrentIndex(self.theme_box.findData(new))
            self.theme_box.blockSignals(False)
        self.apply_ui()
        if save:
            self._save_ui_prefs()

    def set_ui_language(self, locale, save=True):
        locales = {code for _, code in available_locales()}
        new = locale if locale in locales else 'uk'
        if new == self.ui_language:
            return
        self.ui_language = new
        self.settings['locale'] = new
        sidebar_width = UI.sidebar_width(self.ui_scale, self._screen_width())
        if new == 'de':
            sidebar_width = max(sidebar_width, UI.px(256, self.ui_scale))
        elif new == 'en':
            sidebar_width = max(sidebar_width, UI.px(244, self.ui_scale))
        elif new == 'zh':
            sidebar_width = max(sidebar_width, UI.px(220, self.ui_scale))
        elif new != 'uk':
            sidebar_width = max(sidebar_width, UI.px(250, self.ui_scale))    # v3.9.0: довші підписи інших мов
        app = QApplication.instance()
        if app is not None:                                                   # v3.9.0: арабська, іврит, фарсі, урду
            app.setLayoutDirection(Qt.RightToLeft if is_rtl(new) else Qt.LeftToRight)
        self.sidebar.setFixedWidth(sidebar_width)
        if hasattr(self, 'language_box') and self.language_box.currentData() != new:
            self.language_box.blockSignals(True)
            self.language_box.setCurrentIndex(self.language_box.findData(new))
            self.language_box.blockSignals(False)
        self._localize_widget_tree()
        if hasattr(self, 'stock_list'):
            self.refresh_stock_list(self.stock_checked())
        if save:
            self._save_ui_prefs()

    def _ui_text(self, text):
        return translate_text(self.ui_language, ('ui_text', 'gui_text'), text)

    def _set_localized_text(self, widget, text):
        source = str(text)
        localized = self._ui_text(source)
        widget.setProperty('_i18n_source_text', source)
        widget.setText(localized)
        widget.setProperty('_i18n_last_text', localized)

    def _set_localized_tooltip(self, widget, text):
        source = str(text)
        localized = self._ui_text(source)
        widget.setProperty('_i18n_source_toolTip', source)
        widget.setToolTip(localized)
        widget.setProperty('_i18n_last_toolTip', localized)

    def _message(self, kind, parent, title, text, *args):
        """Show a Qt message using the selected application language, including standard buttons."""
        icons = {
            'warning': QMessageBox.Warning,
            'critical': QMessageBox.Critical,
            'information': QMessageBox.Information,
            'question': QMessageBox.Question,
        }
        box = QMessageBox(icons[kind], self._ui_text(title), self._ui_text(text),
                          parent=parent)
        buttons = args[0] if args else (
            QMessageBox.Yes | QMessageBox.No if kind == 'question' else QMessageBox.Ok)
        box.setStandardButtons(buttons)
        if len(args) > 1:
            box.setDefaultButton(args[1])
        for button, label in ((QMessageBox.Ok, 'OK'), (QMessageBox.Yes, 'Так'),
                              (QMessageBox.No, 'Ні'), (QMessageBox.Cancel, 'Скасувати')):
            qt_button = box.button(button)
            if qt_button is not None:
                qt_button.setText(self._ui_text(label))
        return box.exec()

    def _localize_widget_tree(self, root=None):
        """Apply the selected locale to widget text while retaining the source text.

        Widgets are still authored in Ukrainian during the migration. Keeping
        the original text as a Qt property makes switching languages reversible
        and also picks up widgets/dialogs created after startup.
        """
        root = root or self
        widgets = [root] + root.findChildren(QWidget)

        def localize_property(widget, prop, getter, setter):
            try:
                current = getter()
                source_prop = f'_i18n_source_{prop}'
                last_prop = f'_i18n_last_{prop}'
                source = widget.property(source_prop)
                last = widget.property(last_prop)
                if source is None or current != last:
                    source = current
                    widget.setProperty(source_prop, source)
                localized = self._ui_text(source)
                if current != localized:
                    setter(localized)
                widget.setProperty(last_prop, localized)
            except (AttributeError, RuntimeError, TypeError):
                pass

        for widget in widgets:
            if isinstance(widget, LocalizedPlainTextEdit):
                widget.set_translator(self._ui_text)
            if widget.isWindow():
                localize_property(widget, 'windowTitle', widget.windowTitle, widget.setWindowTitle)
            if callable(getattr(widget, 'text', None)) and callable(getattr(widget, 'setText', None)):
                localize_property(widget, 'text', widget.text, widget.setText)
            if callable(getattr(widget, 'toolTip', None)) and callable(getattr(widget, 'setToolTip', None)):
                localize_property(widget, 'toolTip', widget.toolTip, widget.setToolTip)
            if callable(getattr(widget, 'placeholderText', None)) and callable(getattr(widget, 'setPlaceholderText', None)):
                localize_property(widget, 'placeholderText', widget.placeholderText, widget.setPlaceholderText)
            if isinstance(widget, QComboBox):
                sources = widget.property('_i18n_source_items')
                if not isinstance(sources, list):
                    sources = [widget.itemText(i) for i in range(widget.count())]
                    widget.setProperty('_i18n_source_items', sources)
                elif widget.count() > len(sources):
                    sources += [widget.itemText(i) for i in range(len(sources), widget.count())]
                    widget.setProperty('_i18n_source_items', sources)
                for i, source in enumerate(sources[:widget.count()]):
                    translated = self._ui_text(source)
                    if widget.itemText(i) != translated:
                        widget.setItemText(i, translated)
                item_tips = widget.property('_i18n_source_item_tips')
                if not isinstance(item_tips, list):
                    item_tips = [widget.itemData(i, Qt.ToolTipRole) for i in range(widget.count())]
                    widget.setProperty('_i18n_source_item_tips', item_tips)
                elif widget.count() > len(item_tips):
                    item_tips += [widget.itemData(i, Qt.ToolTipRole)
                                  for i in range(len(item_tips), widget.count())]
                    widget.setProperty('_i18n_source_item_tips', item_tips)
                for i, source in enumerate(item_tips[:widget.count()]):
                    if source:
                        translated = self._ui_text(source)
                        if widget.itemData(i, Qt.ToolTipRole) != translated:
                            widget.setItemData(i, translated, Qt.ToolTipRole)
            if isinstance(widget, QTabWidget):
                sources = widget.property('_i18n_source_tabs')
                if not isinstance(sources, list):
                    sources = [widget.tabText(i) for i in range(widget.count())]
                    widget.setProperty('_i18n_source_tabs', sources)
                elif widget.count() > len(sources):
                    sources += [widget.tabText(i) for i in range(len(sources), widget.count())]
                    widget.setProperty('_i18n_source_tabs', sources)
                for i, source in enumerate(sources[:widget.count()]):
                    translated = self._ui_text(source)
                    if widget.tabText(i) != translated:
                        widget.setTabText(i, translated)
            if isinstance(widget, QTableWidget):
                for i in range(widget.columnCount()):
                    item = widget.horizontalHeaderItem(i)
                    if item is None:
                        continue
                    source_prop = f'_i18n_header_source_{i}'
                    last_prop = f'_i18n_header_last_{i}'
                    source = widget.property(source_prop)
                    last = widget.property(last_prop)
                    if source is None or item.text() != last:
                        source = item.text()
                        widget.setProperty(source_prop, source)
                    translated = self._ui_text(source)
                    if item.text() != translated:
                        item.setText(translated)
                    widget.setProperty(last_prop, translated)
                for r in range(widget.rowCount()):
                    for c in range(widget.columnCount()):
                        item = widget.item(r, c)
                        if item is None:
                            continue
                        source_prop = f'_i18n_cell_source_{r}_{c}'
                        last_prop = f'_i18n_cell_last_{r}_{c}'
                        source = widget.property(source_prop)
                        last = widget.property(last_prop)
                        if source is None or item.text() != last:
                            source = item.text()
                            widget.setProperty(source_prop, source)
                        translated = self._ui_text(source)
                        if item.text() != translated:
                            item.setText(translated)
                        widget.setProperty(last_prop, translated)

    def _load_ui_prefs(self):
        """Масштаб, тема і мова читаються з user_settings.json лише якщо увімкнено збереження."""
        try:
            if self.remember and self.user_path.exists():
                data = json.loads(self.user_path.read_text(encoding='utf-8-sig'))
                p = UI.ui_prefs(data.get('ui') if isinstance(data, dict) else None)
                ui = data.get('ui') if isinstance(data, dict) else {}
                locales = {code for _, code in available_locales()}
                language = ui.get('language') if isinstance(ui, dict) else None
                if language not in locales:
                    language = data.get('locale') if isinstance(data, dict) else None
                if language not in locales:
                    language = self.settings.get('locale', 'uk')
                if language not in locales:
                    language = 'uk'
                return p['scale'], p['theme'], language
        except Exception:
            pass
        locale = self.settings.get('locale', 'uk')
        locales = {code for _, code in available_locales()}
        return UI.DEFAULT_SCALE, UI.DEFAULT_THEME, locale if locale in locales else 'uk'

    def _save_ui_prefs(self):
        """Пише лише ключ «ui» і лише коли користувач увімкнув «Зберігати мої налаштування»."""
        if not self.remember or not self.user_path.exists():
            return
        try:
            data = json.loads(self.user_path.read_text(encoding='utf-8-sig'))
            if not isinstance(data, dict) or not data.get('remember'):
                return
            data['ui'] = dict(scale=self.ui_scale, theme=self.ui_theme, language=self.ui_language)
            data['locale'] = self.ui_language
            self.user_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
        except Exception:
            pass

    def eventFilter(self, obj, ev):
        """Ctrl + колесо миші у вікні програми = масштаб інтерфейсу (по кроку на «клацання»)."""
        if ev.type() == QEvent.Wheel and (ev.modifiers() & Qt.ControlModifier) \
                and isinstance(obj, QWidget) and obj.window() is self:
            self._wheel_acc += ev.angleDelta().y()
            if abs(self._wheel_acc) >= 120:
                self.zoom_soft(1 if self._wheel_acc > 0 else -1)
                self._wheel_acc = 0
            return True
        return super().eventFilter(obj, ev)

    def set_stage(self, text):
        """Поточний етап розрахунку під смугою прогресу (порожній — приховано)."""
        self._set_localized_text(self.stage, text)
        self.stage.setVisible(bool(text))

    def set_status(self, text, state=''):
        """Кольоровий рядок статусу: state = ok / warn / error / cancel (колір задає таблиця стилів теми)."""
        self._set_localized_text(self.status, text)
        self.status.setProperty('state', state)
        self.status.style().unpolish(self.status)
        self.status.style().polish(self.status)
        self.status.setVisible(bool(text))

    def _load_settings(self):
        """Corrupt / incomplete settings.json must not kill the start: defaults + visible warning."""
        base, sp = default_settings(), self.root / 'settings.json'
        if not sp.exists():
            return base, ('settings.json не знайдено — застосовано стандартні налаштування. '
                          'Збережіть їх кнопкою «Зберегти settings.json».')
        try:
            data = json.loads(sp.read_text(encoding='utf-8-sig'))
            if not isinstance(data, dict):
                raise ValueError('очікувався JSON-об’єкт')
        except Exception as e:
            return base, f'settings.json пошкоджено ({e}) — застосовано стандартні налаштування. Файл не змінено.'
        for k, v in base.items():
            if isinstance(v, dict) and isinstance(data.get(k), dict):
                data[k] = dict(v, **data[k])
            elif k not in data or (isinstance(v, dict) and not isinstance(data.get(k), dict)):
                data[k] = v
        return data, ''

    USER_KEYS = ('parameters', 'solver', 'sheets', 'header_row', 'columns', 'locale')

    def _load_user(self):
        ("""user_settings.json має пріоритет над стандартними, лише якщо в ньому remember = true.\n"""
         """Пошкоджений або неправильний файл не ламає запуск: стандартні налаштування + попередження.""")
        if not self.user_path.exists():
            return False, ''
        try:
            data = json.loads(self.user_path.read_text(encoding='utf-8-sig'))
            if not isinstance(data, dict):
                raise ValueError('очікувався JSON-об’єкт')
        except Exception as e:
            return False, f'user_settings.json пошкоджено ({e}) — застосовано стандартні налаштування.'
        if not data.get('remember'):
            return False, ''
        merged = json.loads(json.dumps(self.settings))
        for k in self.USER_KEYS:
            if k not in data:
                continue
            if isinstance(merged.get(k), dict) and isinstance(data[k], dict):
                merged[k] = dict(merged[k], **data[k])
            else:
                merged[k] = data[k]
        try:
            check_gui_parameters(merged['parameters'], merged)        # the SAME validation as the run (SSOT)
            merged['solver'] = solver_config(merged)
        except Exception as e:
            return True, f'Мої налаштування (user_settings.json) мають помилку: {e} — застосовано стандартні.'
        self.settings = merged
        return True, ''

    def save_user(self, s=None, remember=True, quiet=False):
        """Записує user_settings.json. remember=False — значення зберігаються, але при запуску не застосовуються."""
        try:
            s = s if s is not None else self.collect_settings()
            data = {'remember': bool(remember), 'version': VERSION}
            data.update({k: s[k] for k in self.USER_KEYS if k in s})
            data['locale'] = getattr(self, 'ui_language', s.get('locale', 'uk'))
            if remember:
                data['ui'] = dict(scale=self.ui_scale, theme=self.ui_theme, language=self.ui_language)
            self.user_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
            if not quiet:
                self.log.appendPlainText('Мої налаштування збережено (user_settings.json).' if remember else
                                         'Мої налаштування вимкнено: при наступному запуску — стандартні налаштування.')
            return True
        except Exception as e:
            if not quiet:
                self._message('warning', self, 'Мої налаштування', str(e))
            return False

    def on_remember(self, state=None):
        on = self.remember_box.isChecked()
        if on and not self.save_user(remember=True):
            self.remember_box.blockSignals(True); self.remember_box.setChecked(False); self.remember_box.blockSignals(False)
            return
        if not on and self.user_path.exists():
            try:
                self.save_user(remember=False)
            except Exception:
                pass
        self.remember = self.remember_box.isChecked()

    def restore_defaults(self):
        if self._message('question',
                self, 'Відновити налаштування за замовчуванням',
                'Повернути всі параметри, ліміти часу і структуру даних до стандартних значень?' +
                ('\nВаші збережені налаштування буде перезаписано стандартними.' if self.remember_box.isChecked() else '')
        ) != QMessageBox.Yes:
            return
        self.settings = json.loads(json.dumps(self.defaults))
        locale = self.settings.get('locale', 'uk')
        if hasattr(self, 'ui_language'):
            self.set_ui_language(locale, save=False)
        self._fill_fields(self.settings)
        if self.remember_box.isChecked():
            self.save_user(json.loads(json.dumps(self.defaults)), remember=True, quiet=True)
        self.log.appendPlainText('Відновлено налаштування за замовчуванням.')

    def _set_params(self, params):
        if hasattr(self, 'stock_list') and 'StockParts' in params:
            self.refresh_stock_list(params.get('StockParts') or [])
        for k in DEFAULTS:
            w, v = self.fields[k], params.get(k, DEFAULTS[k])
            if isinstance(w, QComboBox):
                i = w.findData(v)
                if i < 0 and k in CHOICES:
                    i = next((j for j, (lbl, code) in enumerate(CHOICES[k])
                              if str(lbl).lower() == str(v).strip().lower()), -1)
                w.setCurrentIndex(i if i >= 0 else 0)
            else:
                w.setText('' if v is None else (f'{v:g}' if isinstance(v, float) else str(v)))
        if hasattr(self, 'conf_tol'):
            self.apply_conflicts()

    def _fill_fields(self, st):
        if hasattr(self, 'ui_language'):
            locale = st.get('locale', 'uk')
            locales = {code for _, code in available_locales()}
            if locale in locales:
                self.set_ui_language(locale, save=False)
        params, _ = migrate(st.get('parameters', {}))
        self._set_params(params)
        cur = dict(SOLVER_DEFAULTS, **st.get('solver', {}))
        for k, w in self.solver_fields.items():
            w.setText(str(cur.get(k, SOLVER_DEFAULTS[k])))
        self._fill_extra(cur)
        mode_code = normalize_calc_mode(cur.get('calc_mode', 'Середній'))
        if mode_code:
            cur['calc_mode'] = mode_code
        self.mode_box.setCurrentIndex(max(0, self.mode_box.findData(cur.get('calc_mode', CALC_MEDIUM))))
        self.apply_mode(keep=True)
        self.apply_conflicts()

    def _build_run_tab(self):
        w = QWidget(); w.setObjectName('page')
        lay = QVBoxLayout(w)
        self._lay(lay, (28, 24, 28, 24), 14)
        lay.addWidget(self._title('Розрахунок'))
        lay.addWidget(self._hint('Розкладка деталей по аркушах. Вхідний файл не змінюється — результат створюється '
                                 'окремим файлом.'))
        files = self._card(); g = QGridLayout(files)
        self._lay(g, (18, 16, 18, 16), 10)
        self.input = QLineEdit()
        default_in = sorted(f for f in (self.root / 'input').glob('*.xlsx') if not f.name.startswith('~$'))
        if default_in:
            self.input.setText(str(default_in[0]))
        self.norms = QLineEdit(str(self.root / 'templates' / 'makeready_norms.xlsx'))
        self.output = QLineEdit(str(self.root / 'output'))
        for r, (title, field, folder) in enumerate((('Вхідний Excel', self.input, False),
                                                    ('Файл норм приладки', self.norms, False),
                                                    ('Папка результату', self.output, True))):
            g.addWidget(QLabel(title), r, 0); g.addWidget(field, r, 1)
            b = QPushButton('Вибрати'); b.clicked.connect(lambda _=False, f=field, d=folder: self.choose(f, d))
            g.addWidget(b, r, 2)
        g.setColumnStretch(1, 1)
        lay.addWidget(files)
        calc = self._card(); cl = QVBoxLayout(calc)
        self._lay(cl, (18, 16, 18, 16), 10)
        row = QHBoxLayout(); self._lay(row, (0, 0, 0, 0), 10)
        self.start = QPushButton('Побудувати план друку'); self.start.setObjectName('primary')
        self.start.clicked.connect(self.launch); row.addWidget(self.start, 4)
        self.stop = QPushButton('Скасувати розрахунок'); self.stop.setObjectName('danger')
        self.stop.clicked.connect(self.ask_cancel); self.stop.setEnabled(False)
        self.stop.setToolTip('Зупиняє розрахунок на будь-якому етапі. Частково записані файли цього запуску видаляються.')
        row.addWidget(self.stop, 1); cl.addLayout(row)
        self.progress = QProgressBar(); self.progress.setTextVisible(False); cl.addWidget(self.progress)
        self.stage = self._hint(''); self.stage.setVisible(False); cl.addWidget(self.stage)
        self.status = QLabel(''); self.status.setObjectName('status'); self.status.setWordWrap(True)
        self.status.setVisible(False); cl.addWidget(self.status)
        lay.addWidget(calc)
        res = self._card(); rl = QVBoxLayout(res)
        self._lay(rl, (18, 14, 18, 16), 8)
        rl.addWidget(self._title('Підсумок останнього розрахунку', 'h2'))
        self.result_box = LocalizedPlainTextEdit(); self.result_box.setReadOnly(True)
        self._scaled(lambda s: self.result_box.setMaximumHeight(UI.px(110, s)))
        self.result_box.setPlaceholderText('Тут з’являться кількість типів, порушення і найкращі варіанти після розрахунку.')
        rl.addWidget(self.result_box)
        lay.addWidget(res)
        tools = self._card(); tg = QGridLayout(tools)
        self._lay(tg, (18, 16, 18, 16), 10)
        self.check_btn = QPushButton('Перевірити вхідний файл'); self.check_btn.clicked.connect(self.check_file)
        self.check_btn.setToolTip('За кілька секунд, без розрахунку: повтори назв, порожні тиражі, підозрілі лаки й фольга, '
                                  'завелика кількість фарб — усі рядки одразу.')
        self.apply_btn = QPushButton('Застосувати варіант…'); self.apply_btn.clicked.connect(self.apply_variant)
        self.apply_btn.setToolTip('Вибрати рядок з листа «Варіанти розрахунку» — його параметри копіюються у вкладку «Параметри».')
        self.compare_btn = QPushButton('Порівняти результати…'); self.compare_btn.clicked.connect(self.compare_files)
        self.compare_btn.setToolTip('Вибрати два файли PrintPlan_*.xlsx — що змінилось: типи, тиражі, розміщення деталей.')
        self.template_btn = QPushButton('Шаблон вхідного файлу…'); self.template_btn.clicked.connect(self.export_template)
        self.template_btn.setToolTip('Створює в обраній папці зразок вхідного файла (Excel з прикладами всіх допустимих варіантів '
                                     'значень у кожній колонці) і опис умов його формування (.md) — щоб передати ШІ для '
                                     'перетворення таблиць менеджерів у формат калькулятора.')
        buttons = [self.check_btn, self.apply_btn, self.compare_btn, self.template_btn]
        for title, fn in (('Опис умов обробки', self.show_rules),
                          ('Відкрити результат', lambda: self.open_path(self.last_result)),
                          ('Відкрити PDF схем', self.open_pdf),
                          ('Відкрити output', lambda: self.open_path(self.output.text())),
                          ('Відкрити logs', lambda: self.open_path(self.root / 'logs')),
                          ('Файл налаштувань', self.show_settings_file)):
            b = QPushButton(title); b.clicked.connect(fn); buttons.append(b)
            if title == 'Файл налаштувань':
                b.setToolTip('Відкриває папку програми і виділяє файл параметрів (user_settings.json або settings.json),\n'
                             'щоб передати його іншому користувачу для звірки результатів.')
        for i, b in enumerate(buttons):
            b.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            alone = i == len(buttons) - 1 and len(buttons) % 3 == 1          # остання кнопка сама в рядку — на всю ширину
            tg.addWidget(b, i // 3, i % 3, 1, 3 if alone else 1)
        for c in range(3):
            tg.setColumnStretch(c, 1)
        lay.addWidget(tools)
        logc = self._card(); ll = QVBoxLayout(logc)
        self._lay(ll, (18, 14, 18, 16), 8)
        ll.addWidget(self._title('Журнал', 'h2'))
        self.log = LocalizedPlainTextEdit(); self.log.setReadOnly(True)
        self._scaled(lambda s: self.log.setMinimumHeight(UI.px(150, s)))
        ll.addWidget(self.log, 1)
        lay.addWidget(logc, 1)
        self._add_page(self._scroll_page(w), 'Розрахунок')

    def _build_params_tab(self):
        tabs = QTabWidget(); self.fields = {}; self.param_pages = []; self.params_tabs = tabs
        saved, _ = migrate(self.settings.get('parameters', {}))
        for title, keys in GROUPS.items():
            box, form = self._card_form()
            for k in keys:
                v = saved.get(k, DEFAULTS[k])
                if k in CHOICES:
                    f = QComboBox()
                    for lbl, val in CHOICES[k]:
                        f.addItem(self._ui_text(lbl), val)
                    f.setCurrentIndex(next((i for i, (lbl, val) in enumerate(CHOICES[k])
                                            if str(val) == str(v) or str(lbl).lower() == str(v).strip().lower()), 0))
                    holder = f
                else:
                    f = QLineEdit('' if v is None else (f'{v:g}' if isinstance(v, float) else str(v)))
                    f.setValidator(QRegularExpressionValidator(QRegularExpression(RX_PCT if k in PCT_KEYS else RX_INT), f))
                    self._max_w(f, 150)
                    if k == 'TolPartsMax':
                        f.setPlaceholderText('наприклад 3')
                    if k == 'MaxTypesPerPart':
                        f.setPlaceholderText('0 = без обмеження')
                    holder = f
                    if k in PCT_KEYS:
                        f.setPlaceholderText('наприклад 15 або 0,5')
                        holder = QWidget(); hl = QHBoxLayout(holder); hl.setContentsMargins(0, 0, 0, 0)
                        hl.addWidget(f); hl.addWidget(QLabel('%'))
                f.setToolTip(self._ui_text(TIPS.get(k, '')))
                self.fields[k] = f
                form.addRow(self._ui_text(PARAM_LABELS[k]), holder)
            if title == 'Аркуш':
                form.addRow(self._hint('«Неповний залишковий аркуш» — лише для залишку деталі, яка сама не заповнює аркуш '
                                   '(див. підказку поля).'))
                form.addRow(self._hint('«Максимум типів аркушів для однієї деталі» — критерій комбінування: одна й та сама деталь\n'
                                   'стоїть не більше ніж на стількох різних типах аркушів (0 — без обмеження).'))
            if title == 'Тираж, допуск, приладка':
                self.conf_tol = QLabel(''); self.conf_tol.setWordWrap(True)
                self.conf_tol.setObjectName('note')
                form.addRow(self.conf_tol)
                form.addRow(self._hint('Допуск діє лише для N деталей (програма сама вибирає яких); решта — точно в кількість.\n'
                                   'Підказки, що саме прибере тип, — листи «Резерв типів», «Блокування груп», «Ціна типів».'))
                self.stock_list = QListWidget()
                self._scaled(lambda s: self.stock_list.setMinimumHeight(UI.px(180, s)))
                self.stock_list.itemChanged.connect(lambda _=None: self.update_stock_enabled())
                self.stock_list.setToolTip('Позначте галочками «ходові» деталі, які можна друкувати понад замовлення без '
                                           'ліміту допуску вгору (надлишок — на склад). Діє, якщо «Деталі на склад» = Так.')
                self.stock_btn = QPushButton('Оновити перелік з вхідного файла')
                self.stock_btn.clicked.connect(lambda: self.refresh_stock_list())
                self.stock_info = QLabel('')
                form.addRow(self._hint('Деталі на склад (галочками, перелік з вхідного файла):'))
                form.addRow(self.stock_list)
                row_w = QWidget(); rl = QHBoxLayout(row_w); rl.setContentsMargins(0, 0, 0, 0)
                rl.addWidget(self.stock_btn); rl.addWidget(self.stock_info); rl.addStretch(1)
                form.addRow(row_w)
                self.fields['StockEnabled'].currentIndexChanged.connect(lambda _=0: self.update_stock_enabled())
            if title == 'Фарби і лаки':
                form.addRow(self._hint('У вхідному файлі «+» у Colors / ВД лак 1-ий прогін / ВД-лак 2-ий прогін / Lacquer_UF: до «+» — лице, після — зворот.\n'
                                   'Кожен прогін лаку ВД, ліміт фарб, CMYK / Pantone і УФ перевіряються окремо для кожної сторони.'))
            if title == 'Фольга і тиснення':
                form.addRow(self._hint('Різні кольори в одному потоці — заборонено.'))
                self.conf_foil = QLabel(''); self.conf_foil.setWordWrap(True)
                self.conf_foil.setObjectName('note')
                form.addRow(self.conf_foil)
                m = self.settings.get('machine', {})
                form.addRow(self._hint('Стала машини (лише settings.json → machine): максимум потоків фольги (вставок) = '
                                   f'{m.get("MaxFoilFlows", 8)}.'))
            sc = QScrollArea(); sc.setWidgetResizable(True); sc.setWidget(self._wrap_page(box)); tabs.addTab(sc, title)
            self.param_pages.append(box)
        box, form = self._card_form()
        form.addRow(self._hint('Ліміти часу точних розв’язувачів. Більший ліміт — точніший результат (менше аркушів до видачі),\n'
                           'але довший розрахунок. Кількість типів зазвичай доводиться за секунди.'))
        cur = dict(SOLVER_DEFAULTS, **self.settings.get('solver', {}))
        # v3.2.0: режим розрахунку (Легкий / Середній / Важкий / Ручний)
        self.mode_box = QComboBox()
        for code in (CALC_LIGHT, CALC_MEDIUM, CALC_HEAVY, CALC_MANUAL):
            label = CALC_LABELS_UK[code]
            localized_label = self._ui_text(label)
            self.mode_box.addItem(localized_label, code)
            self.mode_box.setItemData(self.mode_box.count() - 1, self._ui_text(MODE_TIPS[label]), Qt.ToolTipRole)
        self.mode_box.setToolTip(self._ui_text('Легкий / Середній / Важкий — ліміти часу, потоки CP-SAT, кількість альтернатив і пар задає '
                                 'режим (поля нижче тьмяні). Ручний — поля нижче редагуєте самі.\n'
                                 'Режим не залежить від ядер ПК, тому той самий режим дає той самий результат на будь-якому ПК '
                                 '(слабкий ПК рахує довше). Рекомендація за ядрами — праворуч.'))
        rec = recommended_mode()
        self.mode_hint = QLabel(self._ui_text(f'Ядер процесора: {os.cpu_count() or "?"} — рекомендовано: «{rec}». {MODE_TIPS[rec]}'))
        self.mode_hint.setWordWrap(True); self.mode_hint.setObjectName('hint')
        form.addRow('Режим розрахунку', self.mode_box)
        form.addRow(self.mode_hint)
        self.solver_fields = {}
        for k, (label, lo, hi) in SOLVER_LIMITS.items():
            f = QLineEdit(str(cur.get(k, SOLVER_DEFAULTS[k])))
            f.setValidator(QRegularExpressionValidator(QRegularExpression(RX_SEC), f))
            self._max_w(f, 150)
            f.setPlaceholderText(self._ui_text(f'{lo}–{hi}, стандартно {SOLVER_DEFAULTS[k]}'))
            f.setToolTip(self._ui_text(f'Від {lo} до {hi} секунд. Стандартно {SOLVER_DEFAULTS[k]} с.'))
            holder = QWidget(); hl = QHBoxLayout(holder); hl.setContentsMargins(0, 0, 0, 0)
            hl.addWidget(f); hl.addWidget(QLabel('с'))
            self.solver_fields[k] = f
            form.addRow(self._ui_text(label), holder)
        form.addRow(self._hint('«Варіанти розрахунку»:'))
        self.extra_fields = {}
        for k, (label, lo, hi) in SOLVER_EXTRA.items():
            f = QLineEdit(str(cur.get(k, SOLVER_DEFAULTS[k])))
            f.setValidator(QRegularExpressionValidator(QRegularExpression(r'\d{0,2}'), f))
            self._max_w(f, 150)
            f.setPlaceholderText(self._ui_text(f'{lo}–{hi}, стандартно {SOLVER_DEFAULTS[k]}'))
            f.setToolTip(self._ui_text({'scenario_processes': '0 = авто: до 4 процесів, по одному на 2 ядра процесора; 1 = послідовно.',
                          'pair_scenarios': 'Пари перемикачів, що найбільше змінили результат; 0 = не рахувати.',
                          'alt_count': 'Скільки інших розкладок з тією самою кількістю типів показати (лист «Альтернативні '
                                       'розкладки»); 0 = не шукати.',
                          'alt_tolerance_pct': 'Альтернатива може мати аркушів (з приладкою) більше за основний результат '
                                               'не більше ніж на цей відсоток.',
                          'workers': 'Потоків CP-SAT. У детермінованому режимі саме це число (а не ядра ПК) задає результат.'
                          }.get(k, '')))
            self.extra_fields[k] = f
            form.addRow(self._ui_text(label), f)
        self.search_box = QComboBox(); self.search_box.addItem('Так', YES); self.search_box.addItem('Ні', NO)
        self.search_box.setToolTip('Пошук мінімального N і мінімального допуску угору / униз, які прибирають порушення або тип.')
        self.extra_fields['search_enabled'] = self.search_box
        form.addRow('Варіанти: пошук мінімального N / допуску', self.search_box)
        flag_tips = {
            'deterministic': 'Так (стандартно) — однаковий вхід і параметри дають однаковий результат на будь-якому ПК: '
                             'фіксована кількість потоків CP-SAT і ліміт у «детермінованому» часі. Ні — швидше на багатоядерному ПК, '
                             'але результат може трохи відрізнятися між запусками.',
            'use_cache': 'Стандартно Ні (v3.6.3): результат залежить лише від вхідного файла і параметрів. Так — найкращі розкладки зберігаються в папці cache поруч із програмою і стають стартом наступного '
                         'розрахунку того самого замовлення (навіть після зміни параметрів, якщо розкладка допустима).',
            'use_pool': 'Так — усі знайдені розкладки (евристика, точна модель, кеш, одиночні деталі і пари) збираються в пул, '
                        'і окрема модель вибирає з них найкращий набір типів і тиражі.',
            'blockers_enabled': 'Так — лист «Що заважає»: яка деталь (або правило) не дає прибрати один тип аркуша.'}
        for k, label in SOLVER_FLAGS.items():
            cb = QComboBox(); cb.addItem('Так', YES); cb.addItem('Ні', NO)
            cb.setToolTip(self._ui_text(flag_tips.get(k, '')))
            self.extra_fields[k] = cb
            form.addRow(self._ui_text(label), cb)
        cbtn = QPushButton('Очистити кеш розв’язків'); cbtn.clicked.connect(self.clear_cache)
        cbtn.setToolTip('Видаляє збережені розкладки (папка cache). Наступний розрахунок почнеться з нуля.')
        form.addRow(cbtn)
        self._fill_extra(cur)
        mode_code = normalize_calc_mode(cur.get('calc_mode', 'Середній'))
        self.mode_box.setCurrentIndex(max(0, self.mode_box.findData(mode_code or CALC_MEDIUM)))
        self.mode_box.currentIndexChanged.connect(lambda _=0: self.apply_mode())
        self.extra_fields['alt_count'].textChanged.connect(lambda _=None: self.apply_mode(keep=True))
        self.apply_mode(keep=True)
        b = QPushButton('Стандартні ліміти'); b.clicked.connect(self.reset_limits); form.addRow(b)
        self.est = QLabel(''); self.est.setWordWrap(True); self.est.setObjectName('hint'); form.addRow('Орієнтовно', self.est)
        for f in self.solver_fields.values():
            f.textChanged.connect(self.update_estimate)
        self.update_estimate()
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setWidget(self._wrap_page(box)); tabs.addTab(sc, 'Розв’язувач і час')
        page = QWidget(); page.setObjectName('page'); pl = QVBoxLayout(page)
        self._lay(pl, (28, 24, 28, 16), 12)
        self.user_bar = self._card(); ub = QHBoxLayout(self.user_bar)
        self._lay(ub, (16, 10, 16, 10), 10)
        self.remember_box = QCheckBox('Зберігати мої налаштування')
        self.remember_box.setToolTip('Увімкнено: ваші параметри, ліміти часу, масштаб і тема зберігаються в user_settings.json '
                                     'і при наступному запуску мають пріоритет над стандартними (settings.json).\n'
                                     'Вимкнено: програма щоразу стартує зі стандартних налаштувань.')
        self.remember_box.setChecked(self.remember)
        self.remember_box.toggled.connect(self.on_remember)
        reset = QPushButton('Відновити налаштування за замовчуванням'); reset.clicked.connect(self.restore_defaults)
        reset.setToolTip('Повертає всі поля до стандартних значень (settings.json). Потрібне підтвердження.')
        ub.addWidget(self.remember_box); ub.addStretch(1); ub.addWidget(reset)
        pl.addWidget(self._title('Параметри'))
        pl.addWidget(self.user_bar); pl.addWidget(tabs, 1)
        self._add_page(page, 'Параметри')
        self.refresh_stock_list(saved.get('StockParts') or [])
        self.input.textChanged.connect(lambda _=None: self.refresh_stock_list())
        for k in ('FoilNoneMix', 'FoilClicheMix'):                  # v3.2.0: суперечливі значення — тьмяні
            self.fields[k].currentIndexChanged.connect(lambda _=0: self.apply_conflicts())
        for k in ('TolPartsMax', 'TolerancePlusPct', 'ToleranceMinusPct'):
            self.fields[k].textChanged.connect(lambda _=None: self.apply_conflicts())
        self.apply_conflicts()

    def current_params_raw(self):
        out = {}
        for k in DEFAULTS:
            w = self.fields[k]
            out[k] = w.currentData() if isinstance(w, QComboBox) else w.text()
        return out

    def apply_conflicts(self):
        """v3.2.0: значення, що суперечать іншим перемикачам, — тьмяні з підказкою (правила — engine.option_conflicts).
        Якщо вибране значення стало суперечливим, вибирається рівнозначне (з записом у журнал)."""
        if getattr(self, '_in_conf', False):
            return
        self._in_conf = True
        try:
            conf = option_conflicts(self.current_params_raw())
            notes_f, notes_t = [], []
            for k in CHOICES:
                w = self.fields[k]
                bad = conf['values'].get(k, {})
                model = w.model()
                for i in range(w.count()):
                    item = model.item(i)
                    v = w.itemData(i)
                    item.setEnabled(v not in bad)
                    w.setItemData(i, bad.get(v, ''), Qt.ToolTipRole)
                if w.currentData() in bad:
                    old = w.currentData()
                    alt = {FC_PLAIN: FC_ONE, FC_ANY: FC_MIXED}
                    w.setCurrentIndex(max(0, w.findData(alt.get(old, old))))
                    self.log.appendPlainText(f'«{PARAM_LABELS[k]}»: «{old}» неможливе за поточних параметрів — '
                                             f'вибрано «{w.currentData()}».')
                for v, why in bad.items():
                    (notes_f if k.startswith('Foil') else notes_t).append(f'Тьмяне «{v}»: {why}.')
            for k in DEFAULTS:
                w = self.fields[k]
                if isinstance(w, QComboBox):
                    continue
                why = conf['fields'].get(k)
                w.setEnabled(not why)
                w.setToolTip(why or TIPS.get(k, ''))
                if why:
                    notes_t.append(f'Неактивне «{PARAM_LABELS[k]}»: {why}.')
            self._set_localized_text(self.conf_foil, '\n'.join(dict.fromkeys(notes_f)))
            self._set_localized_text(self.conf_tol, '\n'.join(dict.fromkeys(notes_t)))
            self.conf_foil.setVisible(bool(notes_f)); self.conf_tol.setVisible(bool(notes_t))
        finally:
            self._in_conf = False

    def apply_mode(self, keep=False):
        """v3.2.0: режим розрахунку. Не «Ручний» — поля лімітів показують значення режиму і неактивні."""
        mode = self.mode_box.currentData()
        manual = mode == CALC_MANUAL
        mode_label = CALC_LABELS_UK.get(mode, mode)
        preset = MODE_PRESETS.get(mode_label, {})
        boxes = dict(self.solver_fields, **{k: w for k, w in self.extra_fields.items() if not isinstance(w, QComboBox)})
        for k, w in boxes.items():
            if not manual and k in preset and not keep:
                w.blockSignals(True); w.setText(str(preset[k])); w.blockSignals(False)
            elif not manual and k in preset:
                w.blockSignals(True); w.setText(str(preset[k])); w.blockSignals(False)
            w.setEnabled(manual or k not in preset)
            if not manual and k in preset:
                self._set_localized_tooltip(
                    w, f'Задає режим «{mode_label}» ({preset[k]}). Щоб змінити — виберіть режим «Ручний».')
        if manual:
            alt0 = (self.extra_fields['alt_count'].text().strip() or '0') == '0'
            self.extra_fields['alt_tolerance_pct'].setEnabled(not alt0)
            self.extra_fields['alt_tolerance_pct'].setToolTip(
                'Неактивне: «Альтернативних розкладок» = 0' if alt0 else
                'Альтернатива може мати аркушів (з приладкою) більше за основний результат не більше ніж на цей відсоток.')
        self.update_estimate()

    def clear_cache(self):
        n = cache_clear()
        self.log.appendPlainText(f'Кеш розв’язків очищено (файлів: {n}).')

    def stock_checked(self):
        """Назви деталей «на склад», позначені галочками."""
        out = []
        for i in range(self.stock_list.count()):
            it = self.stock_list.item(i)
            if it.checkState() == Qt.Checked:
                out.append(it.data(Qt.UserRole))
        return out

    def refresh_stock_list(self, selected=None):
        """Перелік з вхідного файла (engine: precheck.part_names). Позначені деталі, яких немає у файлі, не губляться."""
        sel = list(selected) if selected is not None else self.stock_checked()
        try:
            items = dict(part_items(self.input.text(), self.settings))   # v3.2.3: назва → New Item number
        except Exception:
            items = {}
        names = list(items)
        no = {n: i for i, n in enumerate(names, 1)}       # v3.2.4: № = як у результаті (#01…, порядок вхідного файла)
        self.stock_list.clear()
        for n in names + [n for n in sel if n not in names]:
            if n in items:
                label = f'#{no[n]:02d}   {n}' + (f'   —   {items[n]}' if items[n] else '')
            else:
                label = f'{n}{self._ui_text(" (немає у вхідному файлі)")}'
            it = QListWidgetItem(label)
            it.setToolTip(f'New Item number: {items[n]}' if items.get(n) else 'New Item number: —')
            it.setData(Qt.UserRole, n)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if n in sel else Qt.Unchecked)
            self.stock_list.addItem(it)
        self.update_stock_enabled()

    def update_stock_enabled(self):
        on = self.fields['StockEnabled'].currentData() == 'Так'
        self.stock_list.setEnabled(on)
        n = len(self.stock_checked())
        source = f'вибрано: {n}' + ('' if on else ' (не діє: «Деталі на склад» = Ні)')
        self._set_localized_text(self.stock_info, source)

    def set_running(self, running):
        """Parameters are always active and locked ONLY while the calculation runs."""
        self.params_tabs.setEnabled(not running)
        self.user_bar.setEnabled(not running)
        self.apply_btn.setEnabled(not running)

    def reset_limits(self):
        for k, f in self.solver_fields.items():
            f.setText(str(SOLVER_DEFAULTS[k]))
        self._fill_extra(SOLVER_DEFAULTS)
        mode_code = normalize_calc_mode(SOLVER_DEFAULTS['calc_mode'])
        self.mode_box.setCurrentIndex(max(0, self.mode_box.findData(mode_code or CALC_MEDIUM)))
        self.apply_mode()

    def _fill_extra(self, cur):
        for k, w in self.extra_fields.items():
            v = cur.get(k, SOLVER_DEFAULTS[k])
            if isinstance(w, QComboBox):
                code = NO if str(v).lower() in ('ні', 'false', '0', 'no') else YES
                i = w.findData(code)
                if i < 0:
                    i = w.findData('Ні' if code == NO else 'Так')
                w.setCurrentIndex(max(i, 0))
            else:
                w.setText(str(v))

    def update_estimate(self):
        if not hasattr(self, 'est'):
            return
        try:
            v = {k: float(f.text().replace(',', '.').replace('с', '').strip()) for k, f in self.solver_fields.items()}
            det = getattr(self, 'extra_fields', {}).get('deterministic')
            unit = ('одиниць детермінованого часу (≈ секунд на 8-ядерному ПК; на слабкому ПК довше)'
                    if det is not None and det.currentData() == 'Так' else 'с')
            self._set_localized_text(
                self.est,
                f"до ~{v['group_time_limit_sec']:g} {unit} на кожну групу деталей + доуточнення "
                f"{v.get('lns_time_sec', 0):g}; варіанти — до ~{v['scenario_time_limit_sec']:g} на групу у сценарії")
        except ValueError:
            self._set_localized_text(self.est, 'введіть числа секунд')

    def choose(self, field, folder):
        path = (QFileDialog.getExistingDirectory(self, self._ui_text('Папка результату')) if folder else
                QFileDialog.getOpenFileName(self, self._ui_text('Вибір файла'),
                                            str(self.root / 'input'), 'Excel (*.xlsx *.xlsm)')[0])
        if path:
            field.setText(path)

    def collect_settings(self):
        s = json.loads(json.dumps(self.settings))
        s['locale'] = getattr(self, 'ui_language', s.get('locale', 'uk'))
        s.pop('parameter_source', None)
        params = {}
        for k in DEFAULTS:
            w = self.fields[k]
            if isinstance(w, QComboBox):
                params[k] = w.currentData()
                continue
            t = w.text().strip().replace('%', '').replace(',', '.').replace(' ', '')
            if not t:
                params[k] = None
                continue
            try:
                params[k] = float(t) if '.' in t else int(t)
            except ValueError:
                raise ValueError(f'«{self._ui_text(PARAM_LABELS[k])}»: {self._ui_text("Введіть число")}')
        empty = [PARAM_LABELS[k] for k, v in params.items() if v is None]
        if empty:
            raise ValueError(self._ui_text('Не заповнено: ') + '; '.join(
                self._ui_text(label) for label in empty))
        params['StockParts'] = self.stock_checked()
        if params.get('StockEnabled') == 'Так' and not params['StockParts']:
            raise ValueError('«Деталі на склад» = Так, але не позначено жодної деталі (вкладка «Тираж, допуск, приладка»)')
        check_gui_parameters(params, s)                       # the SAME rules as the run (engine SSOT)
        s['parameters'] = params
        # v3.5.0: вкладку «Структура даних» приховано — лист, рядок заголовків і заголовки колонок беруться з
        # settings.json / user_settings.json (у програмі їх не змінюють); тут лише перевірка, що там не сміття
        s['sheets'] = dict(s.get('sheets') or {})
        if not str(s['sheets'].get('parts') or '').strip():
            raise ValueError('settings.json: назва листа з деталями (sheets → parts) не може бути порожньою')
        hr = str(s.get('header_row', 1)).strip()
        if not hr.isdigit() or int(hr) < 1:
            raise ValueError('settings.json: header_row — ціле число від 1')
        s['header_row'] = int(hr)
        s['columns'] = {k: str(v).strip() for k, v in (s.get('columns') or {}).items()}
        empty = [k for k, v in s['columns'].items() if not v]
        if empty:
            raise ValueError('settings.json: порожній заголовок колонки для ' + ', '.join(empty))
        heads = list(s['columns'].values())
        if len(heads) != len(set(heads)):
            raise ValueError('settings.json: дві колонки мають однаковий заголовок')
        s['solver'] = dict(s.get('solver', {}))
        for k, f in self.solver_fields.items():
            s['solver'][k] = f.text().strip()
        for k, w in self.extra_fields.items():
            s['solver'][k] = w.currentData() if isinstance(w, QComboBox) else (w.text().strip() or None)
        s['solver']['calc_mode'] = self.mode_box.currentData()
        s['solver'] = solver_config(s)
        return s

    def launch(self):
        try:
            s = self.collect_settings()
        except Exception as e:
            self._message('warning', self, 'Параметри', str(e))
            return
        if self.remember_box.isChecked():
            self.save_user(s, remember=True, quiet=True)
        if not Path(self.input.text()).is_file() or Path(self.input.text()).name.startswith('~$'):
            self._message('warning', self, 'Вхідний файл',
                          'Виберіть існуючий Excel-файл (не тимчасовий файл ~$…).')
            return
        if not self.output.text().strip():
            self._message('warning', self, 'Папка результату', 'Виберіть папку результату.')
            return
        self.start.setEnabled(False); self.stop.setEnabled(True); self._set_localized_text(self.stop, 'Скасувати розрахунок')
        self.set_running(True)
        self.progress.setValue(0); self.last_result = ''; self.set_status(''); self.set_stage('')
        self.close_after_cancel = False
        self.pending_sig = (self.input.text(), self.norms.text(), json.dumps(s, sort_keys=True))
        self.worker = Worker(self.input.text(), self.norms.text(), self.output.text(), s)
        self.worker.progress.connect(lambda n, m: (self.progress.setValue(n), self.set_stage(f'{n} % · {m}'),
                                                   self.log.appendPlainText(self._ui_text(m))))
        self.worker.success.connect(self.done)
        self.worker.failure.connect(self.failed)
        self.worker.cancelled.connect(self.on_cancelled)
        self.worker.finished.connect(self.on_finished)
        self.worker.start()

    def ask_cancel(self):
        if not self.worker or not self.worker.isRunning():
            return
        if self._message('question', self, 'Скасувати розрахунок',
                         'Зупинити розрахунок? Результат цього запуску не буде збережено.') == QMessageBox.Yes:
            self.cancel_run()

    def cancel_run(self):
        if self.worker and self.worker.isRunning():
            self.stop.setEnabled(False); self._set_localized_text(self.stop, 'Зупинка…')
            self.log.appendPlainText('Зупинка розрахунку…')
            self.worker.cancel()

    def on_cancelled(self, removed):
        self.log.appendPlainText('Скасовано користувачем.' +
                                 (f' Видалено незавершені файли: {", ".join(removed)}' if removed else ''))
        self.progress.setValue(0)
        self.set_stage('')
        self.set_status('Розрахунок скасовано', 'cancel')

    def on_finished(self):
        self.start.setEnabled(True); self.stop.setEnabled(False); self._set_localized_text(self.stop, 'Скасувати розрахунок')
        self.set_running(False)
        if getattr(self, 'close_after_cancel', False):
            self.close()

    def summary(self):
        f = Path(self.last_result).with_suffix('.summary.json') if self.last_result else None
        return json.loads(f.read_text(encoding='utf-8')) if f and f.exists() else {}

    def done(self, path):
        self.last_result, self.last_sig = path, self.pending_sig
        self.log.appendPlainText('Результат: ' + path)
        sm = self.summary()
        errs = sm.get('selfcheck_errors', [])
        if errs:
            self.set_status(f'Самоперевірка: ПОМИЛКА ({", ".join(errs)}) — див. лист «Самоперевірка»', 'error')
            self._message('critical', self, 'Самоперевірка',
                          'Результат не пройшов самоперевірку: ' + ', '.join(errs) +
                          '\nНе передавайте його в друк — див. лист «Самоперевірка».')
        else:
            ok = str(sm.get('status', '')).startswith('OK')
            self.set_status(f"Статус: {sm.get('status')} · самоперевірка OK ({sm.get('selfcheck_total')}/"
                            f"{sm.get('selfcheck_total')}) · типів: {sm.get('types')} (нижня межа "
                            f"{sm.get('lower_bound')}) · чистих аркушів: {sm.get('good')} · {sm.get('elapsed')} с",
                            'ok' if ok else 'warn')
        self.log.appendPlainText('Метод: ' + str(sm.get('method')))
        self.result_box.set_source_text(self.summary_text(sm))

    @staticmethod
    def summary_text(sm):
        n = lambda v: f'{v:,}'.replace(',', ' ') if isinstance(v, int) else str(v)
        lines = [f"Типів аркушів: {sm.get('types')} (нижня межа {sm.get('lower_bound')}; мінімум доведено: "
                 f"{'так' if sm.get('proven') else 'ні'}) · чистих аркушів: {n(sm.get('good'))} · порушень: "
                 f"{sm.get('violations')}"]
        tv = sm.get('top_variants') or []
        if tv:
            lines.append('Найкращі варіанти без порушень (лист «Варіанти розрахунку»):')
            for i, v in enumerate(tv, 1):
                lines.append(f"  {i}. №{v['no']} {v['name']} — {v['types']} типів, {n(v['good'])} чистих аркушів")
            lines.append('Застосувати параметри варіанта — кнопка «Застосувати варіант…».')
        else:
            lines.append('Варіантів без порушень, кращих за основний результат, не знайдено.')
        tt = sm.get('timing_top') or []                 # v3.6.0: найдовші етапи (лист «Час етапів»)
        if tt:
            lines.append('Час: ' + '; '.join(f'{n} — {sec:g} с ({pc} %)' for n, sec, pc in tt) +
                         f" · CP-SAT викликів: {sm.get('solver_calls', 0)}, ліміт вичерпано: {sm.get('solver_limit_hit', 0)}")
        if sm.get('solver_wall_cap'):                    # v3.6.1
            lines.append(f"Увага: {sm['solver_wall_cap']} викликів розв’язувачів зупинив реальний час, а не детермінований "
                         'ліміт — ця частина результату може відрізнятися на іншому ПК (лист «Час етапів»). CP-SAT: '
                         'settings.json → solver → det_wall_cap_sec = 0; запасні PuLP/HiGHS/CBC (лише без CP-SAT): збільште ліміт порадника.')
        return '\n'.join(lines)

    def _table_dialog(self, title, head, rows, note='', button=None):
        d = QDialog(self); d.setWindowTitle(title); d.resize(*self._dlg_size(1100, 600))
        lay = QVBoxLayout(d)
        lay.setContentsMargins(*(UI.px(16, self.ui_scale),) * 4); lay.setSpacing(UI.px(10, self.ui_scale))
        if note:
            lay.addWidget(QLabel(note))
        t = QTableWidget(len(rows), len(head)); t.setHorizontalHeaderLabels(head)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers); t.setSelectionBehavior(QAbstractItemView.SelectRows)
        t.setSelectionMode(QAbstractItemView.SingleSelection); t.setWordWrap(True)
        t.setAlternatingRowColors(True); t.verticalHeader().setVisible(False)
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                t.setItem(i, j, QTableWidgetItem('' if v is None else str(v)))
        t.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        t.resizeColumnsToContents()
        lay.addWidget(t)
        row = QHBoxLayout(); row.addStretch(1)
        if button:
            b = QPushButton(button[0]); b.clicked.connect(lambda: button[1](t, d)); row.addWidget(b)
        c = QPushButton('Закрити'); c.clicked.connect(d.reject); row.addWidget(c)
        lay.addLayout(row)
        self._localize_widget_tree(d)
        d.exec()

    def check_file(self):
        """«Перевірити вхідний файл» — швидко, без розрахунку; правила ті самі, що в розрахунку (engine)."""
        try:
            s = self.collect_settings()
        except Exception as e:
            self._message('warning', self, 'Параметри', str(e))
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            try:
                res = check_input(self.input.text(), s)
            except Exception as e:
                res = dict(ok=False, rows=[['Помилка', '', '', str(e), '']], summary=str(e))
        finally:
            QApplication.restoreOverrideCursor()
        self.log.appendPlainText(self._ui_text('Перевірка вхідного файла: ' + res['summary']))
        self._table_dialog('Перевірка вхідного файла', ['Рівень', 'Рядок', 'Деталь', 'Повідомлення', 'Що зробити'],
                           res['rows'], res['summary'])

    def _variants_file(self):
        path = self.last_result
        if not path or not Path(path).with_suffix('.variants.json').exists():
            path = QFileDialog.getOpenFileName(self, self._ui_text('Файл результату'), self.output.text(),
                                               'Excel (PrintPlan_*.xlsx)')[0]
        return Path(path).with_suffix('.variants.json') if path else None

    def apply_variant(self):
        vf = self._variants_file()
        if not vf:
            return
        if not vf.exists():
            self._message('information', self, 'Застосувати варіант',
                          'Для цього результату немає варіантів (розрахунок без варіантів).')
            return
        data = [v for v in json.loads(vf.read_text(encoding='utf-8')) if v.get('types') is not None]
        rows = [[v['no'], v['name'], v['types'], v['good'], v['viol'], v['grade'],
                 ', '.join(f'{PARAM_LABELS.get(k, k)} = {x}' for k, x in v['apply'].items()) if v['apply']
                 else v['apply_note']] for v in data]

        def do(table, dlg):
            i = table.currentRow()
            if i < 0:
                self._message('information', dlg, 'Застосувати варіант', 'Виберіть рядок.')
                return
            v = data[i]
            if not v['apply']:
                self._message('information', dlg, 'Застосувати варіант', f"№{v['no']}: {v['apply_note']}")
                return
            try:
                s = self.collect_settings()
                new = apply_overrides(s['parameters'], v['apply'], s)       # validated by the engine (SSOT)
            except Exception as e:
                self._message('warning', dlg, 'Застосувати варіант', str(e))
                return
            self._set_params(new)
            self.log.appendPlainText(f"Застосовано варіант №{v['no']} «{v['name']}»: " +
                                     ', '.join(f'{PARAM_LABELS.get(k, k)} = {x}' for k, x in v['apply'].items()))
            self._message('information', dlg, 'Застосувати варіант',
                          'Параметри застосовано у вкладці «Параметри».\nЗапустіть «Побудувати план друку», '
                          'щоб отримати повний результат з цими параметрами.')
            dlg.accept()
        self._table_dialog('Застосувати варіант', ['№', 'Сценарій', 'Типів', 'Чистих аркушів', 'Порушень', 'Оцінка',
                                                   'Що буде застосовано'], rows,
                           f'Файл: {vf.name}. Виберіть рядок і натисніть «Застосувати вибраний».',
                           ('Застосувати вибраний', do))

    def compare_files(self):
        files = QFileDialog.getOpenFileNames(self, self._ui_text('Виберіть ДВА файли результату'), self.output.text(),
                                             'Excel (PrintPlan_*.xlsx)')[0]
        if len(files) != 2:
            if files:
                self._message('information', self, 'Порівняти результати', 'Виберіть рівно два файли (Ctrl + клік).')
            return
        try:
            path = compare_results(files[0], files[1], self.output.text())
        except Exception as e:
            self._message('warning', self, 'Порівняти результати', str(e))
            return
        self.log.appendPlainText('Порівняння: ' + path)
        self.open_path(path)

    def failed(self, msg, path):
        self.last_result = path
        self.log.appendPlainText(f'Помилка: {msg}\nЗвіт: {path}')
        self._message('warning', self, 'Обробку зупинено',
                      'Перевірте дані. Деталі — у logs та у звіті.\n\n' + msg)

    def open_pdf(self):
        pdf = self.summary().get('pdf')
        if pdf and Path(pdf).exists():
            self.open_path(pdf)
        else:
            self._message('information', self, 'PDF схем', 'PDF ще не створено — запустіть розрахунок.')

    def export_template(self):
        """v3.5.0: зразок вхідного файла (Excel із прикладами всіх допустимих варіантів) + опис умов (.md) — у вибрану папку.
        Весь вміст формує engine (engine/input_template.py); тут лише вибір папки і показ результату."""
        start = self.output.text().strip() or str(self.root / 'output')
        folder = QFileDialog.getExistingDirectory(
            self, self._ui_text('Куди зберегти шаблон вхідного файлу і опис умов'), start)
        if not folder:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            res = build_input_template(folder, self.settings)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            self.log.appendPlainText(f'Шаблон вхідного файлу: помилка — {e}')
            self._message('warning', self, 'Шаблон вхідного файлу', str(e))
            return
        QApplication.restoreOverrideCursor()
        self.log.appendPlainText(f"Шаблон вхідного файлу: {res['xlsx']}\nОпис умов: {res['md']}\n"
                                 f"Рядків-прикладів: {res['rows']}; повідомлень калькулятора на шаблоні: помилок {res['errors']}, "
                                 f"попереджень {res['warnings']} (так задумано — див. лист «Опис_рядків»).")
        self._message('information', self, 'Шаблон вхідного файлу',
                      f"Створено два файли:\n{Path(res['xlsx']).name}\n{Path(res['md']).name}\n\n"
                      f"Папка: {folder}\nПередайте обидва файли ШІ: шаблон показує формат, опис — умови.")
        self.select_in_folder(res['xlsx'])

    def show_rules(self):
        try:
            s = self.collect_settings()
            sig = (self.input.text(), self.norms.text(), json.dumps(s, sort_keys=True))
            rj = Path(self.last_result).with_suffix('.rules.json') if self.last_result else None
            if rj and sig == self.last_sig and rj.exists():
                items, title = json.loads(rj.read_text(encoding='utf-8')), 'Правила останнього запуску'
            else:
                parts, p, _ = read_input(self.input.text(), s)
                items, title = rules(p, s, locale=s.get('locale', 'uk')), 'Правила для вибраного файла і поточних параметрів'
            d = QDialog(self); d.setWindowTitle(title); d.resize(*self._dlg_size(950, 700))
            l = QVBoxLayout(d); t = QPlainTextEdit(); t.setReadOnly(True)
            t.setPlainText(self._ui_text(rule_text(items, locale=s.get('locale', 'uk')))); l.addWidget(t)
            d.exec()
        except Exception as e:
            self._message('warning', self, 'Опис умов обробки', str(e))

    def _params_sig(self, s):
        """Порівнянний відбиток параметрів (ті самі правила, що й розрахунок — engine)."""
        p = check_gui_parameters(s.get('parameters', {}), s)
        par = {k: p[k] for k in DEFAULTS}
        par['StockParts'] = sorted(p.get('StockParts') or ())
        return json.dumps(dict(parameters=par, solver=solver_config(s), sheets=s.get('sheets'),
                               header_row=s.get('header_row'), columns=s.get('columns')),
                          sort_keys=True, ensure_ascii=False, default=str)

    def show_settings_file(self):
        """v3.2.3: відкрити папку програми з виділеним файлом параметрів — щоб передати його для звірки результатів.
        «Зберігати мої налаштування» увімкнено → поточні параметри записуються в user_settings.json і виділяється він.
        Вимкнено і параметри збігаються зі стандартними → settings.json. Вимкнено, але параметри змінені → пропозиція
        зберегти їх у user_settings.json (інакше переданий settings.json не відповідатиме вашому розрахунку)."""
        try:
            s = self.collect_settings()
        except Exception as e:
            self._message('warning', self, 'Файл налаштувань', f'Параметри мають помилку: {e}')
            return
        target = self.root / 'settings.json'
        if self.remember_box.isChecked():
            if not self.save_user(s, remember=True, quiet=True):
                self._message('warning', self, 'Файл налаштувань', 'Не вдалося записати user_settings.json')
                return
            target = self.user_path
        else:
            try:
                changed = self._params_sig(s) != self._params_sig(json.loads(json.dumps(self.defaults)))
            except Exception:
                changed = True
            if changed:
                ans = self._message(
                    'question', self, 'Файл налаштувань',
                    'Поточні параметри відрізняються від стандартних (settings.json).\n\n'
                    'Зберегти їх у user_settings.json і показати цей файл? Буде увімкнено «Зберігати мої налаштування».\n'
                    'Ні — показати стандартний settings.json (він НЕ відповідає поточним параметрам).',
                    QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel)
                if ans == QMessageBox.Cancel:
                    return
                if ans == QMessageBox.Yes:
                    if not self.save_user(s, remember=True, quiet=True):
                        self._message('warning', self, 'Файл налаштувань',
                                      'Не вдалося записати user_settings.json')
                        return
                    self.remember_box.blockSignals(True); self.remember_box.setChecked(True); self.remember_box.blockSignals(False)
                    self.remember = True
                    target = self.user_path
        if not target.exists():
            self._message('warning', self, 'Файл налаштувань', f'Файл не знайдено: {target}')
            return
        if s.get('solver', {}).get('use_cache') == 'Так':          # v3.3.0: відтворюваність звірки
            self.log.appendPlainText('Для звірки з іншим ПК: «Кеш розв’язків» = Так — старт розрахунку залежить від '
                                     'попередніх запусків на цьому ПК. Для однакового результату на обох ПК поставте '
                                     '«Кеш розв’язків» = Ні (вкладка «Розв’язувач і час») і перерахуйте.')
        self.log.appendPlainText(f'Файл налаштувань: {target}' + (
            '  (іншому користувачу: покласти поруч із програмою — діє з пріоритетом над settings.json)'
            if target.name == 'user_settings.json' else ''))
        self.select_in_folder(target)

    def select_in_folder(self, path):
        path = Path(path).resolve()
        if os.name == 'nt':
            import subprocess
            try:
                subprocess.Popen(f'explorer /select,"{path}"')
                return
            except Exception:
                pass
        self.open_path(path.parent)

    def open_path(self, path):
        if path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(Path(path).resolve())))

    def closeEvent(self, ev):
        if not self.worker or not self.worker.isRunning():
            if self.remember_box.isChecked():
                try:
                    self.save_user(self.collect_settings(), remember=True, quiet=True)
                except Exception:
                    pass
            self._zoom_timer.stop()
            self.update_timer.stop()
            QApplication.instance().removeEventFilter(self)
            ev.accept()
            return
        ev.ignore()
        if self.close_after_cancel:
            return
        if self._message('question', self, 'Розрахунок триває',
                         'Розрахунок триває. Скасувати його і вийти з програми?') == QMessageBox.Yes:
            self.close_after_cancel = True
            self.cancel_run()


def main():
    try:                                      # v3.4.0: дробові масштаби Windows (125 %, 150 %) без округлення — чіткий шрифт
        QGuiApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    except Exception:
        pass
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    w = MainWindow()
    w.show()
    return app.exec()


if __name__ == '__main__':
    raise SystemExit(main())

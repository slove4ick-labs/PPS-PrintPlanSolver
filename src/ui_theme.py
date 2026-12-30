"""Тема і масштаб інтерфейсу (v3.4.0). Чистий Python: Qt підключається лише всередині make_palette(), тому логіку
масштабу, тем і таблицю стилів (QSS) можна перевірити без Qt. Бізнес-правил тут немає."""
from string import Template

SCALES = (75, 90, 100, 110, 125, 150, 175, 200)      # «Масштаб інтерфейсу», %
DEFAULT_SCALE = 100
THEMES = ('system', 'light', 'dark')
THEME_LABELS = {'system': 'Як у системі', 'light': 'Світла', 'dark': 'Темна'}
DEFAULT_THEME = 'system'
BASE_PT = 10.0                                         # розмір шрифту при 100 %, пт
FONT_FAMILIES = ('Segoe UI Variable Text', 'Segoe UI', 'Noto Sans', 'Cantarell', 'Ubuntu', 'DejaVu Sans')


def normalize_scale(value):
    """100, '125', '125 %', 130 → найближче дозволене значення зі SCALES; сміття → 100."""
    try:
        v = float(str(value).replace('%', '').replace(',', '.').strip())
    except (TypeError, ValueError):
        return DEFAULT_SCALE
    if v != v or v in (float('inf'), float('-inf')):
        return DEFAULT_SCALE
    return min(SCALES, key=lambda s: (abs(s - v), s))


def step_scale(current, direction):
    """Наступний (direction > 0) або попередній (< 0) крок масштабу; на краях лишається на місці."""
    i = SCALES.index(normalize_scale(current))
    i = min(len(SCALES) - 1, max(0, i + (1 if direction > 0 else -1 if direction < 0 else 0)))
    return SCALES[i]


def normalize_theme(value):
    t = str(value or '').strip().lower()
    return t if t in THEMES else DEFAULT_THEME


def ui_prefs(data):
    """Налаштування інтерфейсу з user_settings.json (ключ «ui»); будь-яке сміття → стандартні значення."""
    data = data if isinstance(data, dict) else {}
    return dict(scale=normalize_scale(data.get('scale', DEFAULT_SCALE)), theme=normalize_theme(data.get('theme')))


def px(n, scale):
    """Розмір у пікселях при заданому масштабі (мінімум 1 px для додатних значень)."""
    v = round(n * scale / 100.0)
    return max(1, v) if n > 0 else int(v)


def sidebar_width(scale, screen_width=None):
    """Ширина бічного меню: 232 px × масштаб, але не більше 30 % ширини екрана (великий масштаб на малому екрані)."""
    w = px(232, scale)
    return min(w, max(px(150, 100), int(screen_width * 0.3))) if screen_width else w


def font_pt(scale, base=BASE_PT):
    return round(base * scale / 100.0, 2)


def pick_family(available, preferred=FONT_FAMILIES):
    """Перший зі списку бажаних шрифтів, що є в системі; інакше None (залишається системний шрифт)."""
    have = {str(a).casefold(): a for a in available}
    for name in preferred:
        if name.casefold() in have:
            return have[name.casefold()]
    return None


def resolve_theme(theme, system_dark):
    t = normalize_theme(theme)
    return ('dark' if system_dark else 'light') if t == 'system' else t


LIGHT = dict(
    bg='#F2F4F8', surface='#FFFFFF', surface2='#F6F8FB', input_bg='#FFFFFF', hover='#E9EEF5', border='#D5DCE6',
    border_strong='#B7C1CF', text='#1B2430', muted='#5A6677', disabled='#9AA5B4', bg_disabled='#EEF1F5',
    accent='#1F6FEB', accent_hover='#1A5FCC', accent_pressed='#144FAA', accent_text='#FFFFFF', accent_soft='#E3EEFF',
    accent_disabled='#9DBFF5', danger='#C62828', note='#9C5700', scroll='#C3CBD7', scroll_hover='#9AA6B6',
    track='#DDE3EC', sidebar='#12243F', nav_text='#C9D4E5', nav_hover='#1D3558', nav_active='#27477A',
    nav_active_text='#FFFFFF', brand='#FFFFFF', tip_bg='#1B2430', tip_text='#FFFFFF', ok='#2E7D32', warn='#B4510C',
    error='#C00000', cancel='#6B7686', tab_text='#174FA8')

DARK = dict(
    bg='#0E1319', surface='#171E27', surface2='#1D2631', input_bg='#121820', hover='#243040', border='#2B3745',
    border_strong='#3B4A5C', text='#E6EBF2', muted='#9AA7B8', disabled='#657386', bg_disabled='#161D26',
    accent='#4C9AFF', accent_hover='#6BAEFF', accent_pressed='#3D86E6', accent_text='#08111F', accent_soft='#1B3350',
    accent_disabled='#2A4A73', danger='#FF6B6B', note='#F0B35A', scroll='#3A4757', scroll_hover='#53647A',
    track='#243040', sidebar='#0A0F15', nav_text='#AEBBCD', nav_hover='#152030', nav_active='#1E3A5F',
    nav_active_text='#FFFFFF', brand='#FFFFFF', tip_bg='#E6EBF2', tip_text='#0E1319', ok='#2E7D32', warn='#B4510C',
    error='#C00000', cancel='#6B7686', tab_text='#7DB7FF')

COLORS = {'light': LIGHT, 'dark': DARK}

_QSS = Template(r'''
QWidget { color: $text; }
QWidget:disabled { color: $disabled; }
QMainWindow, QDialog { background: $bg; }
QStackedWidget, QWidget#page { background: $bg; }
QScrollArea { border: none; background: transparent; }
QScrollArea > QWidget > QWidget { background: transparent; }
QLabel { background: transparent; }
QLabel#h1 { font-size: ${f_h1}pt; font-weight: 600; }
QLabel#h2 { font-size: ${f_h2}pt; font-weight: 600; }
QLabel#hint { color: $muted; }
QLabel#note { color: $note; }
QLabel#status { color: #FFFFFF; font-weight: 600; padding: ${p6}px ${p12}px; border-radius: ${p8}px; background: $cancel; }
QLabel#status[state="ok"] { background: $ok; }
QLabel#status[state="warn"] { background: $warn; }
QLabel#status[state="error"] { background: $error; }
QLabel#status[state="cancel"] { background: $cancel; }
QFrame#card { background: $surface; border: 1px solid $border; border-radius: ${p10}px; }
QFrame#card QLabel { background: transparent; }
QFrame#sidebar { background: $sidebar; border: none; }
QFrame#sidebar QLabel { color: $nav_text; }
QFrame#sidebar QLabel#brand { color: $brand; font-size: ${f_h2}pt; font-weight: 700; }
QFrame#sidebar QLabel#brandsub { color: $nav_text; }
QFrame#sidebar QLabel#navcaption { color: $nav_text; font-weight: 600; }
QPushButton { background: $surface2; border: 1px solid $border; border-radius: ${p8}px; padding: ${p6}px ${p14}px; }
QPushButton:hover { background: $hover; border-color: $border_strong; }
QPushButton:pressed { background: $border; }
QPushButton:disabled { color: $disabled; background: $bg_disabled; border-color: $border; }
QPushButton#primary { background: $accent; color: $accent_text; border: 1px solid $accent; font-weight: 600;
    padding: ${p8}px ${p18}px; }
QPushButton#primary:hover { background: $accent_hover; border-color: $accent_hover; }
QPushButton#primary:pressed { background: $accent_pressed; border-color: $accent_pressed; }
QPushButton#primary:disabled { background: $accent_disabled; border-color: $accent_disabled; color: $accent_text; }
QPushButton#danger { background: transparent; color: $danger; border: 1px solid $danger; font-weight: 600;
    padding: ${p8}px ${p18}px; }
QPushButton#danger:hover { background: $danger; color: #FFFFFF; }
QPushButton#danger:disabled { background: transparent; color: $disabled; border-color: $border; }
QPushButton#nav { background: transparent; color: $nav_text; border: none; border-left: ${p3}px solid transparent;
    border-radius: ${p6}px; text-align: left; padding: ${p10}px ${p14}px; }
QPushButton#nav:hover { background: $nav_hover; }
QPushButton#nav:checked { background: $nav_active; color: $nav_active_text; font-weight: 600;
    border-left: ${p3}px solid $accent; }
QFrame#sidebar QComboBox { background: $nav_hover; color: $nav_active_text; border: 1px solid $nav_active; }
QFrame#sidebar QComboBox:hover { border-color: $accent; }
QFrame#sidebar QComboBox QAbstractItemView { background: $nav_hover; color: $nav_active_text; border: 1px solid $nav_active;
    selection-background-color: $accent; selection-color: $accent_text; }
QPushButton#zoom, QToolButton#zoom { background: $nav_hover; color: $nav_active_text; border: none;
    border-radius: ${p6}px; padding: ${p4}px ${p8}px; font-weight: 600; }
QPushButton#zoom:hover, QToolButton#zoom:hover { background: $nav_active; }
QLineEdit, QPlainTextEdit, QTextBrowser, QListWidget, QTableWidget { background: $input_bg;
    border: 1px solid $border; border-radius: ${p6}px; padding: ${p4}px ${p6}px;
    selection-background-color: $accent; selection-color: $accent_text; }
QLineEdit:focus, QPlainTextEdit:focus, QComboBox:focus { border: 1px solid $accent; }
QLineEdit:disabled, QListWidget:disabled { background: $bg_disabled; }
QComboBox { background: $input_bg; border: 1px solid $border; border-radius: ${p6}px; padding: ${p4}px ${p10}px;
    min-height: ${p20}px; }
QComboBox:hover { border-color: $border_strong; }
QComboBox:disabled { background: $bg_disabled; }
QComboBox::drop-down { border: none; width: ${p22}px; }
QComboBox QAbstractItemView { background: $surface; border: 1px solid $border_strong; outline: 0;
    selection-background-color: $accent; selection-color: $accent_text; }
QComboBox QAbstractItemView::item { padding: ${p4}px ${p8}px; min-height: ${p20}px; }
QComboBox QAbstractItemView::item:disabled { color: $disabled; }
QListWidget::item { padding: ${p3}px ${p4}px; }
QListWidget::item:selected { background: $accent_soft; color: $text; }
QTableWidget { gridline-color: $border; alternate-background-color: $surface2; }
QTableWidget::item:selected { background: $accent_soft; color: $text; }
$indicators
QHeaderView::section { background: $surface2; color: $muted; border: none; border-bottom: 1px solid $border;
    padding: ${p6}px ${p8}px; font-weight: 600; }
QProgressBar { background: $track; border: none; border-radius: ${p5}px; min-height: ${p10}px; max-height: ${p10}px;
    text-align: center; color: transparent; }
QProgressBar::chunk { background: $accent; border-radius: ${p5}px; }
QTabWidget::pane { border: none; background: transparent; top: ${p4}px; }
QTabBar { background: transparent; }
QTabBar::tab { background: transparent; color: $muted; padding: ${p7}px ${p14}px; margin-right: ${p4}px;
    border-radius: ${p8}px; }
QTabBar::tab:hover:!selected { background: $hover; color: $text; }
QTabBar::tab:selected { background: $accent_soft; color: $tab_text; font-weight: 600; }
QTabBar::tab:disabled { color: $disabled; }
QScrollBar:vertical { background: transparent; width: ${p12}px; margin: 0; }
QScrollBar::handle:vertical { background: $scroll; border-radius: ${p4}px; min-height: ${p32}px; margin: ${p2}px; }
QScrollBar::handle:vertical:hover { background: $scroll_hover; }
QScrollBar:horizontal { background: transparent; height: ${p12}px; margin: 0; }
QScrollBar::handle:horizontal { background: $scroll; border-radius: ${p4}px; min-width: ${p32}px; margin: ${p2}px; }
QScrollBar::handle:horizontal:hover { background: $scroll_hover; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; border: none; background: none; }
QScrollBar::add-page, QScrollBar::sub-page { background: none; }
QToolTip { background: $tip_bg; color: $tip_text; border: 1px solid $border_strong; padding: ${p4}px ${p6}px; }
QMessageBox { background: $surface; }
''')


INDICATORS = ('unchecked', 'checked', 'unchecked_d', 'checked_d')


def icon_dir():
    import tempfile
    from pathlib import Path
    return Path(tempfile.gettempdir()) / 'pps_ui_icons'


def make_indicator_icons(theme, scale):
    """PNG-індикатори галочок (QCheckBox і галочки в списках) під тему і масштаб: {стан: шлях}.
    Малюється через Qt (QImage/QPainter), файли кешуються в тимчасовій папці; будь-яка помилка — {} (тоді Qt
    малює стандартні індикатори). Додатково створюється варіант @2x для екранів з масштабом ≥ 200 %."""
    try:
        from PySide6.QtCore import Qt, QRectF
        from PySide6.QtGui import QColor, QImage, QPainter, QPainterPath, QPen
        c = COLORS['dark' if theme == 'dark' else 'light']
        s = normalize_scale(scale)
        size = px(16, s)
        d = icon_dir()
        d.mkdir(parents=True, exist_ok=True)
        out = {}
        for state in INDICATORS:
            checked, off = state.startswith('checked'), state.endswith('_d')
            base = d / f'{theme}_{s}_{state}.png'
            for k, suffix in ((1, ''), (2, '@2x')):
                path = base.with_name(base.stem + suffix + '.png')
                if not path.exists():
                    n = size * k
                    img = QImage(n, n, QImage.Format_ARGB32_Premultiplied)
                    img.fill(Qt.transparent)
                    p = QPainter(img)
                    p.setRenderHint(QPainter.Antialiasing, True)
                    fill = c['accent_disabled'] if (checked and off) else c['accent'] if checked else \
                        c['bg_disabled'] if off else c['input_bg']
                    edge = c['accent_disabled'] if (checked and off) else c['accent'] if checked else \
                        c['border'] if off else c['border_strong']
                    w = max(1.0, 1.4 * k * s / 100)
                    p.setPen(QPen(QColor(edge), w))
                    p.setBrush(QColor(fill))
                    p.drawRoundedRect(QRectF(w / 2, w / 2, n - w, n - w), 0.25 * n, 0.25 * n)
                    if checked:
                        tick = QPen(QColor(c['accent_text']), max(1.6, 0.13 * n))
                        tick.setCapStyle(Qt.RoundCap); tick.setJoinStyle(Qt.RoundJoin)
                        p.setPen(tick); p.setBrush(Qt.NoBrush)
                        path_ = QPainterPath()
                        path_.moveTo(0.26 * n, 0.52 * n); path_.lineTo(0.43 * n, 0.69 * n); path_.lineTo(0.75 * n, 0.32 * n)
                        p.drawPath(path_)
                    p.end()
                    img.save(str(path))
            out[state] = base.as_posix()
        return out
    except Exception:
        return {}


def _indicator_qss(icons, s):
    if not icons or any(k not in icons for k in INDICATORS):
        return ''
    n = px(16, s)
    sel = lambda st: f'QCheckBox::indicator:{st}, QListWidget::indicator:{st}'
    return (f'QCheckBox {{ spacing: {px(8, s)}px; background: transparent; }}\n'
            f'QCheckBox::indicator, QListWidget::indicator {{ width: {n}px; height: {n}px; }}\n'
            f'{sel("unchecked")} {{ image: url("{icons["unchecked"]}"); }}\n'
            f'{sel("checked")} {{ image: url("{icons["checked"]}"); }}\n'
            f'{sel("unchecked:disabled")} {{ image: url("{icons["unchecked_d"]}"); }}\n'
            f'{sel("checked:disabled")} {{ image: url("{icons["checked_d"]}"); }}')


def build_qss(theme, scale, base_pt=BASE_PT, icons=None):
    """Таблиця стилів: усі розміри (відступи, радіуси, ширини) множаться на масштаб; кольори — з теми.
    icons — результат make_indicator_icons (необов’язково; без нього галочки малює стиль Fusion)."""
    pal = COLORS['dark' if theme == 'dark' else 'light']
    s = normalize_scale(scale)
    m = dict(pal)
    m['indicators'] = _indicator_qss(icons, s)
    for n in range(0, 41):
        m[f'p{n}'] = px(n, s)
    m['f_h1'] = round(font_pt(s, base_pt) * 1.5, 2)
    m['f_h2'] = round(font_pt(s, base_pt) * 1.2, 2)
    return _QSS.substitute(m)


def make_palette(theme):
    """QPalette для Fusion (те, що не покриває QSS: діалоги, меню, вимкнені елементи). Qt — лише тут."""
    from PySide6.QtGui import QColor, QPalette
    c = COLORS['dark' if theme == 'dark' else 'light']
    pal = QPalette()
    for role, key in ((QPalette.Window, 'bg'), (QPalette.WindowText, 'text'), (QPalette.Base, 'input_bg'),
                      (QPalette.AlternateBase, 'surface2'), (QPalette.Text, 'text'), (QPalette.Button, 'surface2'),
                      (QPalette.ButtonText, 'text'), (QPalette.ToolTipBase, 'tip_bg'), (QPalette.ToolTipText, 'tip_text'),
                      (QPalette.Highlight, 'accent'), (QPalette.HighlightedText, 'accent_text'),
                      (QPalette.PlaceholderText, 'disabled'), (QPalette.Link, 'accent')):
        pal.setColor(role, QColor(c[key]))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        pal.setColor(QPalette.Disabled, role, QColor(c['disabled']))
    return pal

"""Перевірка інтерфейсу v3.4.0 (масштаб, тема, збереження) БЕЗ показу вікон: платформа Qt «offscreen».
Викликається з run_tests.py окремим процесом (будь-яка помилка Qt не валить набір тестів).
Програма працює в тимчасовій копії папки (settings.json, templates, input, CHANGELOG.md): user_settings.json, який
створює перевірка, не потрапляє в реальну папку програми. Змінна PPS_SHOT_DIR — зберегти знімки вікна (для розробника)."""
from pathlib import Path
import sys, os, json, time, shutil, re

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
CASES = []


def case(name):
    def deco(fn):
        CASES.append((name, fn))
        return fn
    return deco


def make_root(base):
    """Тимчасова «папка програми» для вікна."""
    base = Path(base)
    if base.exists():
        shutil.rmtree(base, ignore_errors=True)
    base.mkdir(parents=True)
    for n in ('settings.json', 'CHANGELOG.md'):
        shutil.copy(ROOT / n, base / n)
    shutil.copytree(ROOT / 'templates', base / 'templates')
    shutil.copytree(ROOT / 'input', base / 'input')
    return base


OPEN = []


def new_window(G, root):
    for old in OPEN:                                          # закриті вікна не лишаються й не сповільнюють таблицю стилів
        old.close()
        old.deleteLater()
    OPEN.clear()
    from PySide6.QtCore import QCoreApplication, QEvent
    QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
    G.project_root = lambda: root
    w = G.MainWindow()
    OPEN.append(w)
    w.show()
    G.QApplication.instance().processEvents()
    return w


def shot(w, name):
    d = os.environ.get('PPS_SHOT_DIR')
    if d:
        Path(d).mkdir(parents=True, exist_ok=True)
        G_app().processEvents()
        w.grab().save(str(Path(d) / f'{name}.png'))


def G_app():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance()


@case('Вікно створюється: 3 сторінки (Розрахунок / Параметри / Що змінено), навігація і підпис версії')
def t_window():
    w = new_window(G, ROOT_T)
    names = [b.text() for b in w.nav_buttons]
    ok = (w.pages.count() == 3 and names == ['Розрахунок', 'Параметри', 'Що змінено']
          and w.nav_buttons[0].isChecked() and w.ui_scale == 100 and w.ui_theme == 'system')
    for i in (1, 2, 0):
        w.nav_buttons[i].click()
        ok = ok and w.pages.currentIndex() == i and w.nav_buttons[i].isChecked()
    w.pages.setCurrentIndex(2)
    ok = ok and w.nav_buttons[2].isChecked() and G.VERSION in w.windowTitle() and G.VERSION in w.about.toPlainText()
    w.close()
    return ok, (names, w.ui_scale, w.windowTitle())


@case('English GUI: all static text, tooltips, placeholders, and combo items have translations')
def t_english_localization():
    from PySide6.QtWidgets import QLabel, QPushButton, QCheckBox, QRadioButton, QGroupBox, QComboBox
    from PySide6.QtWidgets import QWidget
    w = new_window(G, ROOT_T)
    w.set_ui_language('en', save=False)
    native_locale_names = {name for name, _ in G.available_locales()}
    missing = []

    def check(kind, prop, source):
        if not isinstance(source, str) or source in native_locale_names:
            return
        translated = G.translate_text('en', ('ui_text', 'gui_text'), source)
        if re.search(r'[\u0400-\u04ff]', translated):
            missing.append((kind, prop, source, translated))

    for widget in [w] + w.findChildren(QWidget):
        kind = type(widget).__name__
        if isinstance(widget, (QLabel, QPushButton, QCheckBox, QRadioButton, QGroupBox)):
            check(kind, 'text', widget.property('_i18n_source_text'))
        for prop in ('toolTip', 'placeholderText'):
            check(kind, prop, widget.property(f'_i18n_source_{prop}'))
        if isinstance(widget, QComboBox):
            for source in widget.property('_i18n_source_items') or ():
                check(kind, 'item', source)
            for source in widget.property('_i18n_source_item_tips') or ():
                check(kind, 'item tooltip', source)
        if hasattr(widget, 'count') and callable(widget.count) and hasattr(widget, 'tabText'):
            for source in widget.property('_i18n_source_tabs') or ():
                check(kind, 'tab', source)

    w.close()
    return not missing, missing[:40] or 'all static GUI strings are translated'


@case('English errors, logs, and Qt dialogs are translated and switch back to Ukrainian')
def t_english_errors_logs_dialogs():
    from PySide6.QtWidgets import QDialog, QMessageBox, QTableWidget, QLabel, QPushButton
    w = new_window(G, ROOT_T)
    w.set_ui_language('en', save=False)
    errors = []
    w.fields['LongSide'].setText('invalid')
    try:
        w.collect_settings()
    except ValueError as exc:
        errors.append(str(exc))

    messages = []
    old_exec_message = QMessageBox.exec

    def capture_message(box):
        labels = {
            button: box.button(button).text()
            for button in (QMessageBox.Ok, QMessageBox.Yes, QMessageBox.No, QMessageBox.Cancel)
            if box.button(button) is not None
        }
        messages.append((box.windowTitle(), box.text(), labels))
        return QMessageBox.Ok

    QMessageBox.exec = capture_message
    try:
        w._message('warning', w, 'Параметри', errors[0])
        w._message('question', w, 'Відновити налаштування за замовчуванням',
                   'Повернути всі параметри, ліміти часу і структуру даних до стандартних значень?',
                   QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel)
    finally:
        QMessageBox.exec = old_exec_message

    dialogs = []
    old_exec = QDialog.exec
    QDialog.exec = lambda dialog: dialogs.append(dialog) or 0
    try:
        w._table_dialog('Перевірка вхідного файла',
                        ['Рівень', 'Рядок', 'Деталь', 'Повідомлення', 'Що зробити'],
                        [['Error', '2', 'Sample part', 'Invalid quantity', 'Correct the value']],
                        'Input workbook check')
    finally:
        QDialog.exec = old_exec
    dialog = dialogs[0]
    dialog_text = [dialog.windowTitle()]
    dialog_text.extend(label.text() for label in dialog.findChildren(QLabel))
    dialog_text.extend(button.text() for button in dialog.findChildren(QPushButton))
    table = dialog.findChild(QTableWidget)
    dialog_text.extend(table.horizontalHeaderItem(i).text() for i in range(table.columnCount()))

    w.log.appendPlainText('Метод: exact solver')
    w.log.appendPlainText('Помилка: invalid input')
    log_english = w.log.toPlainText()
    w.set_status('Розрахунок скасовано', 'cancel')
    status_english = w.status.text()
    summary = G.MainWindow.summary_text({
        'types': 2, 'lower_bound': 2, 'proven': True, 'good': 1200, 'violations': 0,
        'top_variants': [{'no': 1, 'name': 'Sample', 'types': 2, 'good': 1200}],
        'timing_top': [('heuristic', 3, 20)],
    })
    w.result_box.set_source_text(summary)
    result_english = w.result_box.toPlainText()
    w.set_ui_language('uk', save=False)
    roundtrip = (
        'Метод: exact solver' in w.log.toPlainText()
        and 'Розрахунок скасовано' in w.status.text()
        and 'Типів аркушів:' in w.result_box.toPlainText()
    )
    w.close()

    all_english = messages and all(
        not re.search(r'[\u0400-\u04ff]', text)
        for text in (*messages[0][:2], *messages[1][:2], *messages[1][2].values(),
                     *dialog_text, status_english, log_english, result_english)
    )
    return bool(all_english and roundtrip), {
        'error_translated': bool(errors) and not re.search(r'[\u0400-\u04ff]', errors[0]),
        'message_translated': bool(messages) and not any(
            re.search(r'[\u0400-\u04ff]', text) for text in (*messages[0][:2], *messages[1][:2])),
        'buttons_translated': bool(messages) and messages[1][2] == {
            QMessageBox.Yes: 'Yes', QMessageBox.No: 'No', QMessageBox.Cancel: 'Cancel',
        },
        'dialog_translated': not any(re.search(r'[\u0400-\u04ff]', text) for text in dialog_text),
        'log_translated': not bool(re.search(r'[\u0400-\u04ff]', log_english)),
        'status_translated': not bool(re.search(r'[\u0400-\u04ff]', status_english)),
        'summary_translated': not bool(re.search(r'[\u0400-\u04ff]', result_english)),
        'roundtrip': roundtrip,
    }


@case('Масштаб 75–200 %: шрифт, відступи, ширина меню, таблиця стилів; вікно не більше екрана')
def t_scale():
    UI = G.UI
    w = new_window(G, ROOT_T)
    app = G_app()
    base = UI.BASE_PT
    avail = w.screen().availableGeometry()
    bad = []
    for s in UI.SCALES:
        w.set_ui_scale(s, save=False)
        app.processEvents()
        run = w.pages.widget(0).widget().layout().contentsMargins().left()      # сторінка «Розрахунок»
        checks = {
            'шрифт': abs(app.font().pointSizeF() - base * s / 100) < 0.01,
            'меню': w.sidebar.minimumWidth() == UI.sidebar_width(s, avail.width()),
            'відступ': run == UI.px(28, s),
            'qss': f'border-radius: {UI.px(10, s)}px' in app.styleSheet() and '$' not in app.styleSheet(),
            'підпис': w.zoom_btn.text() == f'{s}%',
            'екран': w.minimumWidth() <= avail.width() and w.minimumHeight() <= avail.height()
                     and w.width() <= avail.width() and w.height() <= avail.height(),
        }
        bad += [f'{s}%: {k}' for k, v in checks.items() if not v]
        if s in (75, 150, 200):
            shot(w, f'run_scale_{s}')
    w.set_ui_scale(100, save=False)
    w.close()
    return not bad, bad[:6] or f'перевірено {len(UI.SCALES)} кроків масштабу'


@case('Теми: світла / темна / системна — палітра, таблиця стилів і галочки змінюються без помилок')
def t_theme():
    UI = G.UI
    w = new_window(G, ROOT_T)
    app = G_app()
    seen, bad = {}, []
    for th in ('light', 'dark', 'system', 'dark', 'light'):
        w.set_ui_theme(th, save=False)
        app.processEvents()
        seen[th] = (w.palette().window().color().name().upper(), UI.COLORS['dark' if th == 'dark' else 'light']['bg'])
        if th in ('light', 'dark') and seen[th][0] != seen[th][1].upper():
            bad.append(f'{th}: вікно {seen[th][0]} ≠ {seen[th][1]}')
        if w.theme_box.currentData() != th:
            bad.append(f'{th}: список теми показує {w.theme_box.currentData()}')
    w.pages.setCurrentIndex(1)
    w.params_tabs.setCurrentIndex(3)
    shot(w, 'params_light')
    w.set_ui_theme('dark', save=False)
    shot(w, 'params_dark')
    icons = UI.make_indicator_icons('dark', 125)
    bad += [f'галочка {k}' for k in UI.INDICATORS if k not in icons or not Path(icons[k]).exists()]
    w.close()
    return not bad, bad[:6] or sorted(seen)


@case('Під час розрахунку параметри заблоковані, навігація і масштаб працюють; кольорові статуси')
def t_running():
    w = new_window(G, ROOT_T)
    app = G_app()
    w.set_running(True)
    ok = (not w.params_tabs.isEnabled() and not w.user_bar.isEnabled() and not w.apply_btn.isEnabled()
          and all(b.isEnabled() for b in w.nav_buttons) and w.sidebar.isEnabled())
    w.nav_buttons[1].click()
    w.zoom(1)
    ok = ok and w.pages.currentIndex() == 1 and w.ui_scale == 110
    w.set_running(False)
    ok = ok and w.params_tabs.isEnabled() and w.user_bar.isEnabled() and w.apply_btn.isEnabled()
    states = {}
    for st in ('ok', 'warn', 'error', 'cancel', ''):
        w.set_status('текст' if st else '', st)
        app.processEvents()
        states[st] = (w.status.property('state') or '', not w.status.isHidden())
    ok = ok and states['ok'] == ('ok', True) and states['error'] == ('error', True) and states[''] == ('', False)
    w.set_stage('55 % · етап')
    ok = ok and not w.stage.isHidden() and w.stage.text().startswith('55')
    w.set_stage('')
    ok = ok and w.stage.isHidden()
    w.close()
    return ok, states


@case('Керування: Ctrl + / Ctrl − / Ctrl 0 (дублі комбінацій не створюються), Ctrl + колесо миші, межі масштабу')
def t_zoom():
    from PySide6.QtCore import QPoint, QPointF, Qt
    from PySide6.QtGui import QShortcut, QWheelEvent
    UI = G.UI
    w = new_window(G, ROOT_T)
    app = G_app()
    keys = [sc.key().toString() for sc in w.findChildren(QShortcut)]
    ok = len(keys) == len(set(keys)) and 'Ctrl+0' in keys and any('Ctrl+' in k and ('-' in k) for k in keys) \
        and any(k in ('Ctrl++', 'Ctrl+=') for k in keys)

    def wheel(dy):
        ev = QWheelEvent(QPointF(5, 5), QPointF(5, 5), QPoint(0, 0), QPoint(0, dy), Qt.NoButton, Qt.ControlModifier,
                         Qt.NoScrollPhase, False)
        app.sendEvent(w.log.viewport(), ev)
    wheel(120)
    w._flush_zoom()
    ok = ok and w.ui_scale == 110
    wheel(-60); wheel(-60)                                   # два «півкроки» = один крок вниз
    w._flush_zoom()
    ok = ok and w.ui_scale == 100
    wheel(120); wheel(120); wheel(120)                       # кілька «клацань» поспіль = один перерахунок
    ok = ok and w.ui_scale == 100 and w.zoom_btn.text() == '150%' and w._zoom_timer.isActive()
    w._flush_zoom()
    ok = ok and w.ui_scale == 150
    for _ in range(6):
        w.zoom_soft(1)
    w._flush_zoom()
    top = w.ui_scale
    for _ in range(9):
        w.zoom_soft(-1)
    w._flush_zoom()
    low = w.ui_scale
    w.zoom_btn.click()
    ok = ok and top == UI.SCALES[-1] and low == UI.SCALES[0] and w.ui_scale == 100
    w.close()
    return ok, (keys, top, low)


@case('Збереження: масштаб і тема пишуться в user_settings.json лише при «Зберігати мої налаштування»; сміття → стандартні')
def t_persist():
    root = make_root(Path(ROOT_T).parent / 'persist_root')
    uf = root / 'user_settings.json'
    w1 = new_window(G, root)
    w1.set_ui_scale(150)
    w1.set_ui_theme('dark')
    ok = not uf.exists()                                      # без галочки нічого не записується
    w1.remember_box.setChecked(True)
    data = json.loads(uf.read_text(encoding='utf-8'))
    ok = ok and data.get('remember') is True and data.get('ui') == {
        'scale': 150, 'theme': 'dark', 'language': 'uk'
    }
    w1.set_ui_scale(125)
    ok = ok and json.loads(uf.read_text(encoding='utf-8'))['ui']['scale'] == 125
    w1.close()
    w2 = new_window(G, root)
    ok = ok and (w2.ui_scale, w2.ui_theme, w2.ui_language) == (125, 'dark', 'uk') \
        and w2.theme_box.currentData() == 'dark' \
        and w2.zoom_btn.text() == '125%'
    w2.remember_box.setChecked(False)
    data = json.loads(uf.read_text(encoding='utf-8'))
    ok = ok and data.get('remember') is False and 'ui' not in data
    w2.close()
    w3 = new_window(G, root)
    ok = ok and (w3.ui_scale, w3.ui_theme) == (100, 'system')
    w3.close()
    uf.write_text(json.dumps({'remember': True, 'ui': {'scale': 'abc', 'theme': 7}}), encoding='utf-8')
    w4 = new_window(G, root)
    ok = ok and (w4.ui_scale, w4.ui_theme) == (100, 'system')
    w4.close()
    uf.write_text('{зламано', encoding='utf-8')
    w5 = new_window(G, root)
    ok = ok and (w5.ui_scale, w5.ui_theme) == (100, 'system')
    w5.close()
    return ok, (data, (w5.ui_scale, w5.ui_theme))


@case('Вкладка «Структура даних» прихована; налаштування листа / колонок із файлів зберігаються; нова назва поля міксу фольги')
def t_hidden_tab():
    from PySide6.QtWidgets import QLabel
    from engine import processor as E
    root = make_root(Path(ROOT_T).parent / 'hidden_root')
    uf = root / 'user_settings.json'
    base = json.loads((ROOT / 'settings.json').read_text(encoding='utf-8'))
    w = new_window(G, root)
    tabs = [w.params_tabs.tabText(i) for i in range(w.params_tabs.count())]
    s = w.collect_settings()
    ok = ('Структура даних' not in tabs and tabs[-1] == 'Розв’язувач і час' and len(tabs) == 5
          and s['sheets'] == base['sheets'] and s['header_row'] == base['header_row']
          and s['columns'] == dict(E.default_settings()['columns'], **base['columns'])
          and not any(k.startswith('col_') or k in ('sheet_parts', 'header_row') for k in w.fields))
    new_label = 'Мікс деталей з тисненням фольгою і деталей без тиснення фольгою на аркуші'
    labels = [l.text() for l in w.findChildren(QLabel)]
    ok = ok and new_label in labels and not any('срібна, золота тощо' in x for x in labels)
    w.close()
    # власні лист / заголовки з user_settings.json лишаються і не затираються приховуванням вкладки
    uf.write_text(json.dumps({'remember': True, 'sheets': {'parts': 'Деталі'}, 'header_row': 2,
                              'columns': {'PartName': 'Назва'}}), encoding='utf-8')
    w2 = new_window(G, root)
    s2 = w2.collect_settings()
    ok = ok and s2['sheets'] == {'parts': 'Деталі'} and s2['header_row'] == 2 and s2['columns']['PartName'] == 'Назва' \
        and s2['columns']['RequiredQty'] == 'RequiredQty'
    w2.close()
    uf.write_text(json.dumps({'remember': True, 'header_row': 'x'}), encoding='utf-8')     # сміття в файлі → зрозуміла помилка
    w3 = new_window(G, root)
    try:
        w3.collect_settings()
        junk = 'помилки не було'
    except ValueError as e:
        junk = str(e)
    ok = ok and 'header_row' in junk and 'settings.json' in junk
    w3.close()
    return ok, (tabs, s2['sheets'])
@case('Кнопка «Шаблон вхідного файлу…»: вибір папки → xlsx і md створено, шаблон проходить перевірку входу; кнопка не блокує нічого')
def t_template_button():
    from PySide6.QtWidgets import QFileDialog, QPushButton
    root = make_root(Path(ROOT_T).parent / 'tpl_root')
    w = new_window(G, root)
    out = Path(ROOT_T).parent / 'tpl_out'
    shutil.rmtree(out, ignore_errors=True)
    out.mkdir()
    texts = [b.text() for b in w.findChildren(QPushButton)]
    QFileDialog.getExistingDirectory = staticmethod(lambda *a, **k: str(out))
    shown = []
    w.select_in_folder = lambda p: shown.append(str(p))
    ok = 'Шаблон вхідного файлу…' in texts and w.template_btn.isEnabled()
    w.export_template()
    xs, ms = sorted(out.glob('PrintParts_Template_Full_*.xlsx')), sorted(out.glob('PrintParts_Template_Full_*_Conditions.md'))
    log = w.log.toPlainText()
    res = G.check_input(str(xs[0]), w.collect_settings()) if xs else {'ok': False}
    # v3.5.1: порівнюються самі файли, а не текст шляху — на Windows TEMP може бути коротким 8.3-іменем
    # Windows may return an 8.3 alias while the application reports a resolved path to the same file.
    ok = ok and len(xs) == 1 and len(ms) == 1 and res['ok'] and len(shown) == 1 \
        and os.path.samefile(shown[0], xs[0]) and 'Шаблон вхідного файлу:' in log
    QFileDialog.getExistingDirectory = staticmethod(lambda *a, **k: '')            # скасування вибору — нічого не створюється
    before = len(list(out.iterdir()))
    w.export_template()
    ok = ok and len(list(out.iterdir())) == before
    w.set_running(True)
    ok = ok and w.template_btn.isEnabled()
    w.set_running(False)
    w.close()
    return ok, (len(xs), len(ms), shown[:1])


@case('Auto-update prompts and installer errors are localized')
def t_update_i18n():
    from PySide6.QtWidgets import QMessageBox
    root = make_root(Path(ROOT_T).parent / 'update_root')
    (root / 'logs').mkdir()
    w = new_window(G, root)
    w.ui_language = 'en'
    messages = []
    w._message = lambda _kind, _parent, title, text, *args: (
        messages.append((w._ui_text(title), w._ui_text(text))) or QMessageBox.Yes
    )
    w._update_check_finished({
        'version': '3.8.1',
        'summary': 'Український опис',
        'summary_en': 'English summary',
        'sha256': '0' * 64,
    })
    w._update_show_errors = True
    w._update_job_failed('hash mismatch')

    had_frozen = hasattr(sys, 'frozen')
    previous_frozen = getattr(sys, 'frozen', None)
    sys.frozen = True
    try:
        w._staged_update_package = 'staged.zip'
        w.install_staged_update()
    finally:
        if had_frozen:
            sys.frozen = previous_frozen
        else:
            del sys.frozen
        w.close()

    prompt_title, prompt = messages[0]
    error_title, error = messages[1]
    installer_title, installer_error = messages[2]
    ok = (
        prompt_title == 'Update available'
        and 'English summary' in prompt
        and 'Download and install the update now?' in prompt
        and error_title == 'Automatic updates'
        and error.startswith('Could not prepare the update:\n\nhash mismatch')
        and installer_title == 'Automatic updates'
        and 'The installation component was not found:' in installer_error
        and 'You need to extract the complete application package again.' in installer_error
    )
    return ok, [prompt_title, error_title, installer_title]


if __name__ == '__main__':
    T = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / 'output' / '_gui_check'
    T.mkdir(parents=True, exist_ok=True)
    ROOT_T = make_root(T / 'proot')
    from PySide6.QtWidgets import QApplication, QMessageBox
    app = QApplication([])
    app.setStyle('Fusion')
    for name in ('warning', 'critical', 'information'):                 # модальні вікна в тесті не блокують
        setattr(QMessageBox, name, staticmethod(lambda *a, **k: QMessageBox.Ok))
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)
    QMessageBox.exec = lambda _self: QMessageBox.Ok
    import src.main_gui as G
    prog = T / 'progress.txt'
    out = []

    def mark(line):
        print(line, flush=True)
        with prog.open('a', encoding='utf-8') as f:
            f.write(line + '\n')
    for name, fn in CASES:
        mark('START ' + name)
        t1 = time.time()
        try:
            ok, det = fn()
        except Exception as e:
            ok, det = False, f'{type(e).__name__}: {e}'
        out.append(['Інтерфейс', name, bool(ok), f'{str(det)[:140]} · {time.time() - t1:.0f} с'])
        mark('CASE ' + json.dumps(out[-1], ensure_ascii=False))
    print('RESULT ' + json.dumps(out, ensure_ascii=False), flush=True)
    os._exit(0)

# -*- coding: utf-8 -*-
"""
TrainPro -- auto-generate annotated screenshots from UI element JSON dumps.
Reads JSON files from _analysis/ui_dump/, selects important elements per screen type,
calculates marker positions outside elements, and uses annotate_screenshots.py drawing functions.
"""
import sys, io, os, json, re
if hasattr(sys.stdout, 'buffer'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

# Import drawing functions from the existing script
from annotate_screenshots import annotate, SRC, OUT

# ============================================================
# PATHS
# ============================================================
DUMP_DIR = r"_analysis/ui_dump"

# ============================================================
# SCREEN TYPE DETECTION
# ============================================================

def detect_screen_type(filename, elements, window):
    """Detect screen type based on filename, window size, and element content."""
    base = filename.replace('.json', '')
    w, h = window.get('w', 0), window.get('h', 0)

    # Login screens (480x680)
    if w <= 600:
        if 'error' in base:
            return 'login_error'
        return 'login'

    # Check for dialog window inside main window
    has_dialog = any(
        e['type'] == 'Window' and e['depth'] >= 1
        and e['class'] not in ('Popup',)
        and e.get('name', '') not in ('', 'TrainPro')
        for e in elements
    )

    # Check class names for view type
    classes = {e.get('class', '') for e in elements}
    names_set = {e.get('name', '') for e in elements}

    if 'DashboardView' in classes:
        if 'admin' in base:
            return 'dashboard_admin'
        elif 'employee' in base:
            return 'dashboard_employee'
        return 'dashboard_hr'

    if 'ReportsView' in classes:
        return 'reports'

    # Registration/attendance views (have breadcrumbs "← Сессии")
    if 'RegistrationsView' in classes:
        return 'registrations'

    if has_dialog:
        # Determine dialog type from dialog window name
        for e in elements:
            if e['type'] == 'Window' and e['depth'] >= 1 and e['class'] not in ('Popup',):
                dialog_name = e.get('name', '').lower()
                if 'тренинг' in dialog_name:
                    return 'dialog_training'
                elif 'сессия' in dialog_name or 'сесси' in dialog_name:
                    return 'dialog_session'
                elif 'план' in dialog_name:
                    return 'dialog_plan'
                elif 'пользовател' in dialog_name:
                    return 'dialog_user'
                elif 'регистрац' in dialog_name or 'запис' in dialog_name:
                    return 'dialog_registration'
                elif 'посещаемость' in dialog_name or 'посещени' in dialog_name:
                    return 'dialog_attendance'
                return 'dialog_generic'

    # Table views
    if 'TrainingsView' in classes:
        if 'filter' in base:
            return 'trainings_filter'
        return 'trainings'
    if 'SessionsView' in classes:
        # 25_sessions vs 26_registrations vs 34_dialog_registration
        return 'sessions'
    if 'PlansView' in classes:
        return 'plans'
    if 'UsersView' in classes:
        return 'users'

    return 'unknown'


# ============================================================
# ELEMENT SELECTION PER SCREEN TYPE
# ============================================================

def find_by(elements, **criteria):
    """Find first element matching all criteria. Supports: type, name, name_contains,
    class_, autoId, depth, min_depth, max_depth."""
    for e in elements:
        match = True
        for k, v in criteria.items():
            if k == 'type' and e.get('type') != v:
                match = False
            elif k == 'name' and e.get('name') != v:
                match = False
            elif k == 'name_contains' and v not in e.get('name', ''):
                match = False
            elif k == 'name_re' and not re.search(v, e.get('name', ''), re.IGNORECASE):
                match = False
            elif k == 'class_' and e.get('class') != v:
                match = False
            elif k == 'autoId' and e.get('autoId') != v:
                match = False
            elif k == 'depth' and e.get('depth') != v:
                match = False
            elif k == 'min_depth' and e.get('depth', 0) < v:
                match = False
            elif k == 'max_depth' and e.get('depth', 0) > v:
                match = False
        if match:
            return e
    return None


def find_all(elements, **criteria):
    """Find all elements matching criteria."""
    results = []
    for e in elements:
        match = True
        for k, v in criteria.items():
            if k == 'type' and e.get('type') != v:
                match = False
            elif k == 'name' and e.get('name') != v:
                match = False
            elif k == 'name_contains' and v not in e.get('name', ''):
                match = False
            elif k == 'name_re' and not re.search(v, e.get('name', ''), re.IGNORECASE):
                match = False
            elif k == 'class_' and e.get('class') != v:
                match = False
            elif k == 'autoId' and e.get('autoId') != v:
                match = False
            elif k == 'depth' and e.get('depth') != v:
                match = False
            elif k == 'min_depth' and e.get('depth', 0) < v:
                match = False
            elif k == 'max_depth' and e.get('depth', 0) > v:
                match = False
        if match:
            results.append(e)
    return results


def select_login_elements(elements, is_error=False):
    """Select important elements for login screen."""
    selected = []

    # Logo icon (empty TextBlock near top, 18x18)
    logo_icon = find_by(elements, type='Text', class_='TextBlock', depth=1,
                        name='')
    if logo_icon and logo_icon['ry'] < 150:
        selected.append((logo_icon, 'Логотип (Image)'))

    # Logo text "TrainPro"
    logo_text = find_by(elements, type='Text', name='TrainPro')
    if logo_text:
        selected.append((logo_text, 'Название приложения (TextBlock)'))

    # Welcome title
    welcome = find_by(elements, type='Text', name='С возвращением')
    if welcome:
        selected.append((welcome, 'Приветственный заголовок (TextBlock)'))

    # Username label + field
    uname_label = find_by(elements, type='Text', name='Логин')
    if uname_label:
        selected.append((uname_label, 'Метка поля логин (Label)'))

    uname_field = find_by(elements, type='Edit', autoId='UsernameBox')
    if uname_field:
        selected.append((uname_field, 'Поле ввода логина (TextBox)'))

    # Password label + field
    pwd_label = find_by(elements, type='Text', name='Пароль')
    if pwd_label:
        selected.append((pwd_label, 'Метка поля пароль (Label)'))

    pwd_field = find_by(elements, type='Edit', class_='PasswordBox')
    if pwd_field:
        selected.append((pwd_field, 'Поле ввода пароля (PasswordBox)'))

    # Toggle password button
    toggle = find_by(elements, type='Button', autoId='TogglePassBtn')
    if toggle:
        selected.append((toggle, 'Кнопка показа пароля (ToggleButton)'))

    # Login button
    login_btn = find_by(elements, type='Button', name='Войти в систему')
    if login_btn:
        selected.append((login_btn, 'Кнопка входа (Button)'))

    # Error message (login_error only)
    if is_error:
        err = find_by(elements, type='Text', name_contains='Неверный')
        if err:
            selected.append((err, 'Сообщение об ошибке (TextBlock)'))

    return selected


def select_dashboard_elements(elements, variant='hr'):
    """Select important dashboard elements."""
    selected = []

    # Logo "TrainPro"
    logo_text = find_by(elements, type='Text', name='TrainPro', depth=1)
    if logo_text:
        selected.append((logo_text, 'Логотип TrainPro (TextBlock)'))

    # User name (depth 1, near top right)
    user_names = find_all(elements, type='Text', depth=1)
    user_name_el = None
    user_role_el = None
    for u in user_names:
        if u['rx'] > 1400 and u['ry'] < 80 and u['name'] and u['name'] not in ('TrainPro', '', 'ПА', 'КМ', 'AD'):
            if u['w'] > 30:  # real name, not initials
                if user_name_el is None or u['ry'] < user_name_el['ry']:
                    user_name_el = u
    if user_name_el:
        selected.append((user_name_el, f"Имя пользователя: {user_name_el['name']} (TextBlock)"))

    # User role
    for u in user_names:
        if u['rx'] > 1400 and u['ry'] > 55 and u['ry'] < 80 and u['name']:
            if u['name'] not in ('TrainPro', '', 'ПА', 'КМ', 'AD') and u['h'] <= 15:
                user_role_el = u
    if user_role_el:
        selected.append((user_role_el, f"Роль: {user_role_el['name']} (TextBlock)"))

    # Greeting text
    greeting = find_by(elements, type='Text', name_re=r'^Добрый день')
    if greeting:
        selected.append((greeting, f"Приветствие (TextBlock)"))

    # Subtitle
    subtitle = find_by(elements, type='Text', name_re=r'(статистик|прогресс обучения)')
    if subtitle:
        selected.append((subtitle, f"Подзаголовок (TextBlock)"))

    # Statistics cards: find the big number Text elements (h ≈ 47, depth 3)
    stat_labels = []
    stat_numbers = []
    for e in elements:
        if e['type'] == 'Text' and e.get('depth', 0) == 3:
            if e['h'] >= 40 and e['ry'] >= 200 and e['ry'] <= 280:
                stat_numbers.append(e)
            elif e['h'] <= 16 and e['ry'] >= 195 and e['ry'] <= 215 and e['w'] > 30:
                stat_labels.append(e)

    # Pair labels with numbers by rx proximity
    stat_labels.sort(key=lambda x: x['rx'])
    stat_numbers.sort(key=lambda x: x['rx'])

    for i, num_el in enumerate(stat_numbers):
        # Find closest label above
        closest_label = None
        min_dist = 999
        for lbl in stat_labels:
            dist = abs(lbl['rx'] - num_el['rx'])
            if dist < min_dist:
                min_dist = dist
                closest_label = lbl
        label_name = closest_label['name'] if closest_label else f"Статистика {i+1}"
        selected.append((num_el, f"Карточка: {label_name} — {num_el['name']} (Border)"))

    # "Ближайшие сессии" / "Мои ближайшие сессии"
    sessions_hdr = find_by(elements, type='Text', name_re=r'ближайшие сессии', depth=3)
    if sessions_hdr:
        selected.append((sessions_hdr, f"Блок: {sessions_hdr['name']} (ListBox)"))

    # "Мой прогресс"
    progress_hdr = find_by(elements, type='Text', name='Мой прогресс', depth=3)
    if progress_hdr:
        selected.append((progress_hdr, 'Блок: Мой прогресс (Panel)'))

    # Navigation buttons at bottom (ry > 950)
    nav_buttons = [e for e in elements if e['type'] == 'Button' and e['ry'] > 950 and e['depth'] == 1]
    if nav_buttons:
        # Take the middle button as representative
        nav_buttons.sort(key=lambda x: x['rx'])
        mid = nav_buttons[len(nav_buttons) // 2]
        selected.append((mid, 'Панель навигации (StackPanel)'))

    return selected


def select_table_elements(elements, screen_type):
    """Select important elements for table screens (trainings, sessions, plans, users)."""
    selected = []

    # Section title (large TextBlock, depth 2, near top)
    titles = [e for e in elements
              if e['type'] == 'Text' and e.get('depth', 0) == 2
              and e['h'] >= 30 and e['ry'] < 160 and e['name']]
    if titles:
        title = titles[0]
        selected.append((title, f"Заголовок раздела: {title['name']} (TextBlock)"))

    # Search field (TextBox, depth 2)
    search = find_by(elements, type='Edit', class_='TextBox', min_depth=2, max_depth=2)
    if search and search['ry'] < 250:
        selected.append((search, 'Поле поиска (TextBox)'))

    # ComboBox filter (depth 2, near search)
    combo = find_by(elements, type='ComboBox', min_depth=2, max_depth=2)
    if combo and combo['ry'] < 250:
        selected.append((combo, 'Фильтр по категории (ComboBox)'))

    # CheckBox filter
    chk = find_by(elements, type='CheckBox', min_depth=2, max_depth=2)
    if chk:
        selected.append((chk, f"Фильтр: {chk['name']} (CheckBox)"))

    # Reset button
    reset_btn = find_by(elements, type='Button', name_contains='Сбросить')
    if reset_btn:
        selected.append((reset_btn, 'Кнопка сброса фильтров (Button)'))

    # Add button ("+ Добавить" / "+ Создать")
    add_btn = find_by(elements, type='Button', name_re=r'\+\s*(Добавить|Создать)')
    if add_btn:
        selected.append((add_btn, f"Кнопка: {add_btn['name']} (Button)"))

    # DataGrid column headers
    headers = find_all(elements, type='HeaderItem', class_='DataGridColumnHeader')
    for hdr in headers:
        if hdr['name'] and hdr['name'] not in ('',):
            selected.append((hdr, f"Столбец: {hdr['name']} (DataGridColumn)"))

    # First row action buttons (edit/delete)
    first_edit = find_by(elements, type='Button', name='✏')
    if first_edit:
        selected.append((first_edit, 'Кнопка редактирования (Button)'))

    first_del = find_by(elements, type='Button', name='🗑')
    if first_del:
        selected.append((first_del, 'Кнопка удаления (Button)'))

    # Navigation buttons at bottom
    nav_buttons = [e for e in elements if e['type'] == 'Button' and e['ry'] > 950 and e['depth'] == 1]
    if nav_buttons:
        nav_buttons.sort(key=lambda x: x['rx'])
        mid = nav_buttons[len(nav_buttons) // 2]
        selected.append((mid, 'Панель навигации (StackPanel)'))

    return selected


def select_trainings_filter_elements(elements):
    """Select elements for trainings with active filter."""
    selected = []

    # Title
    title = find_by(elements, type='Text', name='Тренинги', depth=2)
    if title:
        selected.append((title, 'Заголовок раздела (TextBlock)'))

    # Search field
    search = find_by(elements, type='Edit', class_='TextBox', min_depth=2, max_depth=2)
    if search:
        selected.append((search, 'Поле поиска с текстом (TextBox)'))

    # Active CheckBox
    chk = find_by(elements, type='CheckBox', min_depth=2, max_depth=2)
    if chk:
        selected.append((chk, f"Активный фильтр: {chk['name']} (CheckBox)"))

    # Add button
    add_btn = find_by(elements, type='Button', name_re=r'\+\s*Добавить')
    if add_btn:
        selected.append((add_btn, f"Кнопка: {add_btn['name']} (Button)"))

    # DataGrid
    dg = find_by(elements, type='DataGrid')
    if dg:
        selected.append((dg, 'Отфильтрованные результаты (DataGrid)'))

    return selected


def select_registrations_elements(elements):
    """Select elements for registrations/attendance screens."""
    selected = []

    # Breadcrumb: "← Сессии"
    back_btn = find_by(elements, type='Button', name_contains='Сессии')
    if back_btn:
        selected.append((back_btn, 'Кнопка назад: ← Сессии (Button)'))

    # Session info breadcrumb
    session_info = find_by(elements, type='Text', name_contains='·', depth=2)
    if session_info and session_info['ry'] < 130:
        selected.append((session_info, f"Информация о сессии (TextBlock)"))

    # Subtitle line (Конференц-зал / Записей)
    sub_info = find_by(elements, type='Text', name_contains='Записей', depth=2)
    if sub_info:
        selected.append((sub_info, 'Детали: место, тренер, записей (TextBlock)'))

    # Title "Участники"
    title = find_by(elements, type='Text', name='Участники', depth=2)
    if title:
        selected.append((title, 'Заголовок: Участники (TextBlock)'))

    # + Записать button
    add_btn = find_by(elements, type='Button', name_contains='Записать')
    if add_btn:
        selected.append((add_btn, f"Кнопка: {add_btn['name']} (Button)"))

    # Table headers
    headers = find_all(elements, type='HeaderItem', class_='DataGridColumnHeader')
    for hdr in headers:
        if hdr['name']:
            selected.append((hdr, f"Столбец: {hdr['name']} (DataGridColumn)"))

    # Action buttons in first row
    confirm_btn = find_by(elements, type='Button', name='✓')
    if confirm_btn:
        selected.append((confirm_btn, 'Кнопка подтверждения (Button)'))

    cancel_btn = None
    for e in elements:
        if e['type'] == 'Button' and e['name'] == '✕' and e.get('depth', 0) >= 5:
            cancel_btn = e
            break
    if cancel_btn:
        selected.append((cancel_btn, 'Кнопка отклонения (Button)'))

    return selected


def select_dialog_elements(elements, dialog_type):
    """Select elements for dialog screens."""
    selected = []

    # Find the dialog window
    dialog_win = None
    for e in elements:
        if e['type'] == 'Window' and e['depth'] >= 1 and e['class'] not in ('Popup',):
            name = e.get('name', '')
            if name and name != 'TrainPro':
                dialog_win = e
                break

    if not dialog_win:
        return selected

    dialog_rx = dialog_win['rx']
    dialog_ry = dialog_win['ry']
    dialog_w = dialog_win['w']
    dialog_h = dialog_win['h']
    dialog_right = dialog_rx + dialog_w
    dialog_bottom = dialog_ry + dialog_h

    # Filter elements that are inside the dialog
    dialog_elements = []
    for e in elements:
        if (e['rx'] >= dialog_rx and e['ry'] >= dialog_ry
            and e['rx'] + e['w'] <= dialog_right + 5
            and e['ry'] + e['h'] <= dialog_bottom + 5
            and e is not dialog_win):
            dialog_elements.append(e)

    # Dialog title (TitleText autoId or first large TextBlock in dialog)
    title = find_by(dialog_elements, autoId='TitleText')
    if title:
        selected.append((title, f"Заголовок диалога: {title['name']} (TextBlock)"))

    # Close button (✕ in dialog)
    close_btn = find_by(dialog_elements, type='Button', name='✕')
    if close_btn:
        selected.append((close_btn, 'Кнопка закрытия (Button)'))

    # Form fields: Edit, ComboBox, DatePicker, CheckBox, PasswordBox
    # For each, find the label above it (Text element with name, just above the field)
    field_types = {'TextBox', 'PasswordBox', 'ComboBox', 'DatePicker'}
    processed_fields = []

    for e in dialog_elements:
        if e['class'] in field_types and e['type'] in ('Edit', 'ComboBox', 'Custom'):
            # Find label above
            label_name = ''
            best_label = None
            best_dist = 999
            for lbl in dialog_elements:
                if lbl['type'] == 'Text' and lbl['name'] and lbl.get('depth', 0) == e.get('depth', 0):
                    # Label should be above the field (ry < field ry) and horizontally aligned
                    if lbl['ry'] < e['ry'] and abs(lbl['rx'] - e['rx']) < 250:
                        dist = e['ry'] - lbl['ry']
                        if dist < best_dist and dist < 40:
                            best_dist = dist
                            best_label = lbl
            if best_label:
                label_name = best_label['name']

            type_name = e['class']
            if type_name == 'TextBox':
                type_name = 'TextBox'
            elif type_name == 'PasswordBox':
                type_name = 'PasswordBox'

            desc = f"{label_name} ({type_name})" if label_name else f"Поле ввода ({type_name})"
            processed_fields.append((e, desc))

    # Sort fields by vertical position
    processed_fields.sort(key=lambda x: (x[0]['ry'], x[0]['rx']))
    selected.extend(processed_fields)

    # CheckBox in dialog
    checkboxes = find_all(dialog_elements, type='CheckBox')
    for cb in checkboxes:
        selected.append((cb, f"Чекбокс: {cb['name']} (CheckBox)"))

    # Section headers (e.g., "ДАННЫЕ СОТРУДНИКА")
    for e in dialog_elements:
        if e['type'] == 'Text' and e['name'] and e['name'].isupper() and len(e['name']) > 5:
            selected.append((e, f"Секция: {e['name']} (TextBlock)"))

    # Cancel/Save buttons
    cancel_btn = find_by(dialog_elements, type='Button', name='Отмена')
    if cancel_btn:
        selected.append((cancel_btn, 'Кнопка отмены (Button)'))

    save_btn = None
    for e in dialog_elements:
        if e['type'] == 'Button' and e['name'] not in ('', '✕', 'Отмена', 'Показать календарь'):
            if e['ry'] > dialog_bottom - 120:  # near bottom of dialog
                save_btn = e
                break
    if save_btn:
        selected.append((save_btn, f"Кнопка: {save_btn['name']} (Button)"))

    return selected


def select_reports_elements(elements):
    """Select elements for reports screen."""
    selected = []

    # Title
    title = find_by(elements, type='Text', name='Отчёты', depth=2)
    if title:
        selected.append((title, 'Заголовок раздела: Отчёты (TextBlock)'))

    # "Тип отчёта" label
    type_label = find_by(elements, type='Text', name='Тип отчёта')
    if type_label:
        selected.append((type_label, 'Метка: Тип отчёта (TextBlock)'))

    # RadioButtons
    radios = find_all(elements, type='RadioButton')
    for rb in radios:
        selected.append((rb, f"Тип: {rb['name']} (RadioButton)"))

    # "Параметры" label
    params_label = find_by(elements, type='Text', name='Параметры')
    if params_label:
        selected.append((params_label, 'Метка: Параметры (TextBlock)'))

    # Session selector ComboBox
    combo = find_by(elements, type='ComboBox', depth=2)
    if combo:
        selected.append((combo, 'Выбор сессии/сотрудника (ComboBox)'))

    # Date pickers
    date_pickers = find_all(elements, type='Custom', class_='DatePicker')
    for i, dp in enumerate(date_pickers):
        label = 'Период с' if i == 0 else 'по'
        selected.append((dp, f"Дата: {label} (DatePicker)"))

    # Export button
    export_btn = find_by(elements, type='Button', name_contains='Excel')
    if export_btn:
        selected.append((export_btn, f"Кнопка: {export_btn['name']} (Button)"))

    # Navigation
    nav_buttons = [e for e in elements if e['type'] == 'Button' and e['ry'] > 950 and e['depth'] == 1]
    if nav_buttons:
        nav_buttons.sort(key=lambda x: x['rx'])
        mid = nav_buttons[len(nav_buttons) // 2]
        selected.append((mid, 'Панель навигации (StackPanel)'))

    return selected


def select_sessions_elements(elements):
    """Select elements for sessions screen (no search/filter, just DataGrid)."""
    selected = []

    # Title
    title = find_by(elements, type='Text', name='Сессии', depth=2)
    if title:
        selected.append((title, 'Заголовок раздела: Сессии (TextBlock)'))

    # Add button
    add_btn = find_by(elements, type='Button', name_re=r'\+\s*Добавить')
    if add_btn:
        selected.append((add_btn, f"Кнопка: {add_btn['name']} (Button)"))

    # Column headers
    headers = find_all(elements, type='HeaderItem', class_='DataGridColumnHeader')
    for hdr in headers:
        if hdr['name']:
            selected.append((hdr, f"Столбец: {hdr['name']} (DataGridColumn)"))

    # Action buttons
    first_edit = find_by(elements, type='Button', name='✏')
    if first_edit:
        selected.append((first_edit, 'Кнопка редактирования (Button)'))

    first_del = find_by(elements, type='Button', name='🗑')
    if first_del:
        selected.append((first_del, 'Кнопка удаления (Button)'))

    # Navigation
    nav_buttons = [e for e in elements if e['type'] == 'Button' and e['ry'] > 950 and e['depth'] == 1]
    if nav_buttons:
        nav_buttons.sort(key=lambda x: x['rx'])
        mid = nav_buttons[len(nav_buttons) // 2]
        selected.append((mid, 'Панель навигации (StackPanel)'))

    return selected


# ============================================================
# MARKER PLACEMENT
# ============================================================

def compute_marker_position(el, screen_w, screen_h):
    """Compute marker position outside the element.
    Returns (marker_x, marker_y, target_x, target_y)."""
    rx = el['rx']
    ry = el['ry']
    w = el['w']
    h = el['h']
    cx = el['cx']
    cy = el['cy']

    # For wide elements (e.g. TextBlock stretched across screen), target near text start
    if w > screen_w * 0.6 and el.get('type') in ('Text', 'Edit'):
        target_x = rx + min(w, 200)
    else:
        target_x = cx
    target_y = cy

    # Special: statistics card numbers (big text in cards area) — always place marker ABOVE
    if el.get('depth', 0) >= 3 and h >= 30 and ry >= 180 and ry <= 300:
        marker_x = cx
        marker_y = ry - 30
        target_y = ry + h // 2
        return max(20, min(screen_w - 20, marker_x)), max(20, marker_y), target_x, target_y

    # Decide placement based on element position
    if rx < 400:
        # Element on LEFT side -> place marker to the LEFT
        marker_x = rx - 50
        marker_y = cy
    elif rx > 1400:
        # Element on RIGHT side -> place marker to the RIGHT
        marker_x = rx + w + 30
        marker_y = cy
    else:
        # Element in the middle -> place marker ABOVE
        marker_x = cx
        marker_y = ry - 30

    # For login screens (small), adjust thresholds
    if screen_w <= 600:
        if rx < 100:
            marker_x = rx - 40
            marker_y = cy
        elif rx + w > screen_w - 100:
            marker_x = rx + w + 30
            marker_y = cy
        else:
            marker_x = rx - 40
            marker_y = cy

    # Clip to screen bounds
    marker_x = max(20, min(screen_w - 20, marker_x))
    marker_y = max(20, min(screen_h - 20, marker_y))

    # Limit arrow length to 150px max — if longer, move target closer to marker
    import math
    dx = target_x - marker_x
    dy = target_y - marker_y
    dist = math.sqrt(dx*dx + dy*dy)
    max_arrow = 150
    if dist > max_arrow and dist > 0:
        ratio = max_arrow / dist
        target_x = int(marker_x + dx * ratio)
        target_y = int(marker_y + dy * ratio)

    return marker_x, marker_y, target_x, target_y


def resolve_overlaps(annotations, min_gap=35):
    """Adjust marker positions to avoid overlaps (minimum vertical gap)."""
    if not annotations:
        return annotations

    # Sort by marker_y
    sorted_ann = sorted(annotations, key=lambda a: (a[2], a[1]))  # by my, mx

    for i in range(1, len(sorted_ann)):
        prev_num, prev_mx, prev_my, prev_tx, prev_ty, prev_label = sorted_ann[i - 1]
        curr_num, curr_mx, curr_my, curr_tx, curr_ty, curr_label = sorted_ann[i]

        # Only check overlap if markers are close horizontally
        if abs(curr_mx - prev_mx) < 40:
            if abs(curr_my - prev_my) < min_gap:
                # Push current marker down
                new_my = prev_my + min_gap
                sorted_ann[i] = (curr_num, curr_mx, new_my, curr_tx, curr_ty, curr_label)

    return sorted_ann


# ============================================================
# MAIN PROCESSING
# ============================================================

def process_screen(json_filename):
    """Process a single JSON dump and return (png_filename, annotations_list)."""
    json_path = os.path.join(DUMP_DIR, json_filename)
    with open(json_path, 'r', encoding='utf-8-sig') as f:
        elements = json.load(f)

    if not elements:
        return None, []

    # Get window dimensions
    window = elements[0]
    screen_w = window.get('w', 1936)
    screen_h = window.get('h', 1048)

    # Detect screen type
    screen_type = detect_screen_type(json_filename, elements, window)

    # Select important elements
    if screen_type == 'login':
        selected = select_login_elements(elements, is_error=False)
    elif screen_type == 'login_error':
        selected = select_login_elements(elements, is_error=True)
    elif screen_type in ('dashboard_hr', 'dashboard_employee', 'dashboard_admin'):
        selected = select_dashboard_elements(elements, variant=screen_type.split('_')[-1])
    elif screen_type in ('trainings', 'plans', 'users'):
        selected = select_table_elements(elements, screen_type)
    elif screen_type == 'trainings_filter':
        selected = select_trainings_filter_elements(elements)
    elif screen_type == 'sessions':
        selected = select_sessions_elements(elements)
    elif screen_type in ('registrations',):
        selected = select_registrations_elements(elements)
    elif screen_type == 'reports':
        selected = select_reports_elements(elements)
    elif screen_type.startswith('dialog_'):
        selected = select_dialog_elements(elements, screen_type)
    else:
        # Fallback: try table, then generic
        selected = select_table_elements(elements, screen_type)

    if not selected:
        return None, []

    # Build annotations with marker placement
    annotations = []
    for i, (el, label) in enumerate(selected, start=1):
        mx, my, tx, ty = compute_marker_position(el, screen_w, screen_h)
        annotations.append((i, mx, my, tx, ty, label))

    # Resolve overlaps
    annotations = resolve_overlaps(annotations)

    # Re-number after overlap resolution (they stay in order)
    final = []
    for i, (_, mx, my, tx, ty, label) in enumerate(annotations, start=1):
        final.append((i, mx, my, tx, ty, label))

    png_filename = json_filename.replace('.json', '.png')
    return png_filename, final


# ============================================================
# ENTRY POINT
# ============================================================
if __name__ == '__main__':
    print("=" * 60)
    print("TrainPro Auto-Annotator")
    print("=" * 60)
    print(f"JSON dumps: {DUMP_DIR}")
    print(f"Screenshots: {SRC}")
    print(f"Output: {OUT}")
    print()

    json_files = sorted([f for f in os.listdir(DUMP_DIR) if f.endswith('.json')])
    print(f"Found {len(json_files)} JSON dumps\n")

    total_annotated = 0
    total_markers = 0
    results = {}

    for jf in json_files:
        png_name, annotations = process_screen(jf)
        if png_name and annotations:
            print(f"[{jf}] -> screen type detected, {len(annotations)} markers:")
            for num, mx, my, tx, ty, label in annotations:
                print(f"    {num:2d}. {label}  (marker: {mx},{my} -> target: {tx},{ty})")

            legend = annotate(png_name, annotations)
            if legend:
                results[png_name] = legend
                total_annotated += 1
                total_markers += len(annotations)
            print()
        else:
            print(f"[{jf}] -> SKIP: no important elements found\n")

    print("=" * 60)
    print(f"SUMMARY: {total_annotated} screenshots annotated, {total_markers} total markers")
    print(f"Output directory: {OUT}/")
    print("=" * 60)

    # Print legend per screenshot
    if results:
        print("\nLEGEND:")
        for fname, legend in sorted(results.items()):
            print(f"\n  {fname}:")
            for num, label in legend:
                print(f"    {num}. {label}")

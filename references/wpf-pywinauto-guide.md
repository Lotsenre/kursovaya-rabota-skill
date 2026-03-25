# WPF-специфика: pywinauto и UI Automation

Это руководство содержит детальную информацию по автоматизации скриншотов WPF-приложений через pywinauto и C# UI Automation.

## ОБЯЗАТЕЛЬНО: Анализ кода ПЕРЕД написанием скрипта

**НЕ ПИСАТЬ скрипт скриншотов вслепую.** Перед автоматизацией UI — изучить исходный код проекта:

1. **Views (XAML)** — для каждой формы определить:
   - Тип контрола: `ListBox` vs `DataGrid` vs `ItemsControl` (от этого зависит как кликать по строкам)
   - Кнопки: точный текст (`Content="+ ДОБАВИТЬ"`, `Content="ДЕАКТИВИРОВАТЬ"`)
   - Фильтры: `RadioButton` vs `ComboBox` vs `TabControl`
   - Диалоги: это `UserControl` внутри MainWindow (навигация) или отдельный `Window` (модальное окно)?

2. **ViewModels (CS)** — для каждой команды определить:
   - Что делает команда: `NavigateTo<>()` (навигация внутри окна) vs `ShowDialog<>()` (отдельное окно)
   - CanExecute-условия: нужно ли сначала выбрать элемент в списке?
   - Какой `_dialog.Confirm()` используется: системный `MessageBox` (заголовок "Подтверждение") или кастомный диалог?

3. **Services (CS)** — как реализованы:
   - `IDialogService.ShowDialog<T>()` — создаёт отдельное Window
   - `IDialogService.Confirm()` — системный `MessageBox.Show()` с конкретным заголовком
   - `INavigationService.NavigateTo<T>()` — меняет контент внутри MainWindow (тот же hwnd!)

**Результат анализа** — таблица, которую нужно составить ПЕРЕД написанием скрипта:

| Действие | Тип UI | hwnd меняется? | Как закрыть |
|---|---|---|---|
| Добавить клиента | NavigateTo (UserControl) | Нет | Кнопка "ОТМЕНА" (CancelCommand) |
| Добавить пользователя | ShowDialog (Window) | Да, новое окно | Кнопка "ОТМЕНА" или Alt+F4 |
| Деактивировать | MessageBox.Show | Да, системный диалог | Кнопка "Нет" |

## Эталонный подход: C# UI Automation

**pyautogui/pywinauto НЕ работают** с WPF AllowsTransparency=True окнами — клики и ввод текста не доходят до контролов. Проверено: pyautogui.typewrite, pyperclip+Ctrl+V, SendInput через ctypes — всё мимо. **UI Automation через C#** — единственный надёжный способ для WPF.

Скрипт создаётся как **отдельный C# консольный проект** рядом с основным (например `ScreenshotHelper/`):

**csproj:**
```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net8.0-windows</TargetFramework>
    <UseWPF>true</UseWPF>
    <UseWindowsForms>true</UseWindowsForms>
  </PropertyGroup>
  <ItemGroup>
    <PackageReference Include="System.Drawing.Common" Version="8.0.11" />
  </ItemGroup>
</Project>
```

**Ключевые паттерны:**

```csharp
// 1. Поиск окна по ProcessId (надёжнее чем по title)
var windows = AutomationElement.RootElement.FindAll(TreeScope.Children,
    new PropertyCondition(AutomationElement.ProcessIdProperty, pid));
// Фильтрация: minWidth>800 = main window, maxWidth<600 = login

// 2. Ввод текста в TextBox
if (element.TryGetCurrentPattern(ValuePattern.Pattern, out var vp))
    ((ValuePattern)vp).SetValue(text);

// 3. Ввод пароля (PasswordBox не поддерживает ValuePattern)
edits[0].SetFocus();
System.Windows.Forms.SendKeys.SendWait("{TAB}");
System.Windows.Forms.SendKeys.SendWait(password);

// 4. Клик по кнопке (InvokePattern или native fallback)
if (element.TryGetCurrentPattern(InvokePattern.Pattern, out var p))
    ((InvokePattern)p).Invoke();
else NativeClick((int)(r.X + r.Width/2), (int)(r.Y + r.Height/2));

// 5. Навигация pill-bar по ToolTip
var help = btn.Current.HelpText ?? "";
if (help.Contains(tooltip, StringComparison.OrdinalIgnoreCase)) Invoke(btn);

// 6. Double-click DataGrid row (drill-down)
var dg = parent.FindFirst(TreeScope.Descendants,
    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.DataGrid));
var rows = dg.FindAll(TreeScope.Children,
    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.DataItem));
NativeDoubleClick((int)(r.X + r.Width/3), (int)(r.Y + r.Height/2));

// 7. Скриншот окна
GetWindowRect(hwnd, out RECT rect);
using var bmp = new Bitmap(w, h);
using var g = Graphics.FromImage(bmp);
g.CopyFromScreen(rect.Left, rect.Top, 0, 0, new Size(w, h));

// 8. Свернуть все окна перед началом (чтобы терминал не перекрывал)
EnumWindows((hwnd, _) => {
    if (IsWindowVisible(hwnd)) { GetWindowThreadProcessId(hwnd, out uint pid);
        if (pid != myPid) ShowWindow(hwnd, SW_MINIMIZE); }
    return true; }, IntPtr.Zero);

// 9. Диалоги — скриншот главного окна (overlay), НЕ отдельного окна
// 10. Перелогин: ClickLogout → WaitForAppWindow(maxWidth:600) → TypeInLogin → WaitForAppWindow(minWidth:800) → Maximize
```

**Рабочий референс:** `C:\Users\Ernesto\Desktop\Армяшка\ScreenshotHelper\Program.cs` — полный пример для TrainPro (20 скриншотов, 3 роли, drill-down, диалоги).

## Fallback: Python pywinauto (если C# UI Automation невозможен)

### Обязательные правила для скрипта

- **backend='uia'** — ТОЛЬКО ДЛЯ WPF. `'win32'` не работает с WPF-контролами
- **Тексты кнопок**: всегда искать через **частичное совпадение** — реальные тексты могут отличаться от ожидаемых (например "Операции" вместо "Транзакции")
- **WPF ContentTemplate**: кнопки сайдбара с кастомным шаблоном могут иметь ПУСТОЙ `window_text()`. Fallback — искать по позиции или `element_info.help_text` (UIA HelpText = WPF ToolTip)
- **Засеивание данных**: перед запуском скрипта — вставить тестовые данные через psycopg2, чтобы скриншоты были содержательными
- **Повторная попытка логина**: если после логина окно не сменилось — повторить ввод через `send_keys("^a")` + повтор данных + `{ENTER}`
- **Desktop().windows()** возвращает ВСЕ окна, включая таскбар (48px) — фильтруй по `height > 400`

### WPF-специфика (критические ловушки)

**1. NavigateTo vs ShowDialog — разные стратегии захвата:**
- `NavigateTo<ViewModel>()` меняет контент ВНУТРИ MainWindow — hwnd остаётся тем же. Скриншот делается того же окна.
- `ShowDialog<Window>()` открывает ОТДЕЛЬНОЕ окно — нужно искать новый hwnd. Заголовок диалога может быть любым ("ДОБАВИТЬ ТРЕНЕРА", "ДОБАВИТЬ ПОЛЬЗОВАТЕЛЯ") — **НЕ фильтровать диалоги по имени приложения в заголовке**.

**2. Поиск диалоговых окон — НЕ фильтровать по имени приложения:**
```python
def get_dialog(main_hwnd):
    """Ищем ЛЮБОЕ окно кроме главного (не фильтруем по заголовку!)."""
    # Strategy 1: app.top_window() — лучший вариант для модальных диалогов
    try:
        app2 = Application(backend='uia').connect(path=EXE_PATH)
        top = app2.top_window()
        if top.handle != main_hwnd:
            return top
    except:
        pass
    # Strategy 2: Desktop scan — любое окно кроме системных
    SKIP_TITLES = ['', 'Program Manager', 'Пуск']
    for w in Desktop(backend='uia').windows():
        try:
            if w.handle != main_hwnd and w.rectangle().height() > 50:
                t = w.window_text()
                if t not in SKIP_TITLES:
                    return w
        except:
            continue
    return None
```

**3. Системный MessageBox (WPF `MessageBox.Show`):**
- Создаёт стандартное окно Windows, заголовок берётся из параметра `title` (часто "Подтверждение", "Ошибка")
- Кнопки: "Да"/"Нет" или "OK" — стандартные Windows-кнопки
- **НЕ находится** через `Desktop(backend='uia').windows()` как обычное окно — используй `Application.connect().top_window()` или `findwindows.find_windows(title="Подтверждение")`

**4. WPF PasswordBox:**
- **НЕ поддерживает** `Ctrl+A` (Select All) — это ограничение WPF из соображений безопасности
- Для очистки поля пароля: `send_keys("{END}{BACKSPACE 30}")` вместо `send_keys("^a{DELETE}")`
- `type_keys()` ДОПИСЫВАЕТ текст к существующему — всегда очищать поле перед вводом

**5. ListBox vs DataGrid:**
- WPF `ListBox` + `ListBoxItem` → UIA control_type = `"ListItem"`
- WPF `DataGrid` + `DataGridRow` → UIA control_type = `"DataItem"`
- **Всегда проверять XAML** чтобы знать какой контрол используется. НЕ угадывать.

**6. Стейл-хендлы (stale handles):**
- После логина LoginWindow уничтожается → `main_win` указывает на несуществующее окно → COM Error
- После навигации (`NavigateTo`) контент меняется, но дерево UIA может быть кешировано
- **Решение**: после каждой навигации заново искать окно через `Desktop(backend='uia').windows()`, НЕ хранить ссылку на `app.top_window()` надолго

**7. Незакрытые диалоги блокируют ВСЁ:**
- Модальный диалог (Window.ShowDialog) блокирует MainWindow — все последующие клики по main window игнорируются
- Если `close_dialog()` не сработал — ОБЯЗАТЕЛЬНО fallback через `Alt+F4` и `Escape`
- После КАЖДОГО шага с диалогом — проверить что диалог закрылся, иначе все последующие скриншоты будут с наложением

**8. Скриншот чужого окна:**
- `get_dialog()` без фильтрации по заголовку может вернуть окно другого приложения (VK, Telegram, браузер)
- **Решение**: фильтровать по `process_id` приложения или проверять что окно принадлежит процессу приложения
```python
import psutil
def is_app_window(hwnd):
    """Проверить что окно принадлежит нашему приложению."""
    try:
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        proc = psutil.Process(pid)
        return PROCESS_NAME.lower() in proc.name().lower()
    except:
        return False
```

## Общая стратегия автоматизации WPF-скриншотов

На основе опыта PinkCoin и предыдущих проектов, оптимальная стратегия:

**Фаза 1 — Логин (pywinauto UIA):**
- Скриншот пустой формы, ввод неверных данных → скриншот ошибки, очистка полей, ввод верных → скриншот заполненной формы, логин
- Очистка полей: `{END}` + `{BACKSPACE 30}` (НЕ Ctrl+A для PasswordBox!)

**Фаза 2 — Навигация по страницам (pywinauto UIA или координаты):**
- Если навигационные кнопки видны UIA (в хедере/сайдбаре, НЕ внутри Frame) → `btn.click_input()`
- Если невидимы → координатный клик
- Скриншот каждой страницы

**Фаза 3 — Диалоги (РУЧНОЙ РЕЖИМ):**
- **НЕ пытаться автоматизировать ShowDialog!** Это потеря времени.
- Пользователь открывает диалог → скрипт снимает скриншот foreground window
- Пользователь закрывает диалог → переход к следующему

**Фаза 4 — Отдельные окна (отдельный запуск):**
- Регистрация, восстановление пароля и другие окна, которые открываются ДО логина
- Запустить приложение заново → перейти на нужную форму → скриншот → закрыть

**Ключевые выводы:**
1. pywinauto + WPF Frame = кнопки внутри Frame невидимы → координатный клик
2. WPF ShowDialog = невозможно закрыть извне → ручной режим для диалогов
3. WPF PasswordBox = нет Ctrl+A → `{END}{BACKSPACE 30}`
4. DPI awareness = обязательно `SetProcessDpiAwareness(2)` первой строкой
5. Всегда убивать предыдущие процессы перед запуском

## Известные проблемы WPF-автоматизации

### Проблема: Навигационные кнопки сайдбара не находятся (0 buttons)
**Симптом:** `find_nav_button()` возвращает None для всех страниц, скрипт "стоит на месте".
**Причина:** WPF sidebar использует custom ControlTemplate с emoji-иконками. UIA видит кнопку, но window_text() пустой.
**Решение:** Отказаться от UIA-поиска кнопок. Использовать coordinate-based clicking:
```python
def click_rel(hwnd, rx, ry):
    r = RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(r))
    click(r.left + rx, r.top + ry)
# Координаты определяются из XAML: sidebar 260px, nav items с шагом ~47px
```

### Проблема: find_btn() ловит кнопки с пустым текстом
**Симптом:** Вместо "ДОБАВИТЬ" находит системную кнопку без текста.
**Причина:** `"" in "добавить"` возвращает True в Python — пустая строка "содержится" в любой строке.
**Решение:** Добавить проверку `if t and any(c in t for c in texts)` — пропускать пустые тексты.

### Проблема: Логин вводится дважды после ошибки
**Симптом:** После неверного пароля в поле логина появляется "adminadmin".
**Причина:** `type_keys()` дописывает текст к существующему. WPF PasswordBox не поддерживает Ctrl+A.
**Решение:** Очищать поля через `send_keys("{END}{BACKSPACE 30}")` перед повторным вводом.

### Проблема: Вкладки отчётов не переключаются
**Симптом:** Все 4 скриншота отчётов идентичны (одна и та же вкладка).
**Причина:** Координаты клика по вкладкам TabControl неточные (y=90 вместо y=114, x revenue сдвинут).
**Решение:** Калибровка через визуальную проверку скриншотов. Финальные координаты: y=114, x=[400, 510, 630, 760].

### Проблема: `class_name_re` не поддерживается в UIA backend pywinauto
**Симптом:** `TypeError` при `login_win.descendants(class_name_re="PasswordBox")`.
**Причина:** UIA backend pywinauto не поддерживает regex-фильтрацию по `class_name_re` — это фича только win32 backend.
**Решение:** Использовать `class_name="PasswordBox"` (точное совпадение) вместо regex.

### Проблема: WPF Frame изолирует содержимое от UIA-дерева
**Симптом:** `main_win.descendants(control_type="Button")` не находит кнопки внутри страниц, загруженных через `ContentFrame.Navigate()`. Кнопки навигации в хедере видны, а кнопки "+" на страницах — нет.
**Причина:** WPF `Frame` с `NavigationUIVisibility="Hidden"` создаёт изолированное UIA-поддерево. Элементы внутри Frame-контента невидимы для `descendants()` вызванного на родительском окне.
**Решение:** Использовать координатный клик. Определить координаты кнопок из XAML-разметки:
```python
# Координаты кнопки "+" на странице, относительно окна
ADD_BUTTON_OFFSETS = {
    "accounts":     (1290, 115),
    "transactions": (1290, 115),
    "transfers":    (1290, 115),
    # ... для каждой страницы
}
rect = RECT()
user32.GetWindowRect(hwnd, ctypes.byref(rect))
click(rect.left + offset_x, rect.top + offset_y)
```
**ВАЖНО:** Y-координата может отличаться от расчётной из XAML из-за DPI scaling и толщины заголовка окна. Калибровать визуально.

### Проблема: Модальные WPF диалоги (ShowDialog) невозможно закрыть извне — 7 неудачных попыток
**Симптом:** После открытия модального диалога через `Window.ShowDialog()` его невозможно закрыть программно из внешнего процесса.
**Перепробованные методы и почему они НЕ работают:**

| # | Метод | Почему не работает |
|---|-------|--------------------|
| 1 | `find_button_by_text(dialog, "Отмена")` через pywinauto | pywinauto находит кнопку, но `click_input()` не срабатывает на модальном WPF-окне |
| 2 | `send_keys("{ESCAPE}")` | WPF диалоги без `IsCancel="True"` на кнопке не реагируют на Escape |
| 3 | `PostMessageW(hwnd, WM_CLOSE, 0, 0)` | WPF перехватывает WM_CLOSE в модальном режиме ShowDialog |
| 4 | `PostMessageW(hwnd, WM_SYSCOMMAND, SC_CLOSE, 0)` | Аналогично — ShowDialog блокирует системные команды закрытия |
| 5 | Клик по крестику заголовка `(rect.right-24, rect.top+20)` | Координаты нестабильны, WPF рендерит нестандартный заголовок |
| 6 | `send_keys("%{F4}")` (Alt+F4) | Не доходит до модального окна — перехватывается главным окном |
| 7 | `DestroyWindow(hwnd)` через ctypes | **Крашит всё приложение** — ShowDialog не ожидает уничтожения окна извне |

**Корневая причина:** WPF `Window.ShowDialog()` создаёт модальный цикл сообщений, который блокирует внешнее взаимодействие. pywinauto не имеет надёжного механизма для закрытия таких окон из другого процесса.

**РЕШЕНИЕ — двухфазный подход:**
1. **Автоматизировать то, что можно:** логин (фазы 1-2), навигацию по страницам (кнопки хедера видны UIA), регистрацию (отдельный запуск приложения)
2. **Диалоги — вручную:** пользователь открывает каждый диалог, скрипт делает скриншот активного окна:
```python
# Простой скрипт для ручного режима:
import time
from PIL import ImageGrab
import ctypes

user32 = ctypes.windll.user32
ctypes.windll.shcore.SetProcessDpiAwareness(2)

class RECT(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]

def screenshot_foreground(filename):
    hwnd = user32.GetForegroundWindow()
    r = RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(r))
    img = ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom))
    img.save(filename, "PNG")
```

**Альтернативное решение (если нужна полная автоматизация):** Добавить `IsCancel="True"` на кнопку "Отмена" в XAML каждого диалога — тогда Escape будет работать. Но это требует изменения кода приложения.

### Проблема: Escape в error handler закрывает главное окно
**Симптом:** При ошибке в скрипте обработчик отправлял `send_keys("{ESCAPE}")`, что закрывало MainWindow вместо диалога.
**Причина:** Если диалог уже закрылся или не был в фокусе, Escape уходит в MainWindow.
**Решение:** Убрать `{ESCAPE}` из error handler. Использовать только безопасные fallback-действия (логирование, пропуск шага).

### Проблема: Предыдущий процесс Python зависает, новый запуск ничего не делает
**Симптом:** Скрипт запущен, но ничего не происходит — ни вывод, ни действия.
**Причина:** Предыдущий экземпляр python.exe всё ещё держит соединение с приложением через pywinauto.
**Решение:** Перед каждым запуском убивать оба процесса:
```bash
taskkill //F //IM python.exe 2>/dev/null
taskkill //F //IM AppName.exe 2>/dev/null
sleep 2
```

### Проблема: Случайный переход на форму регистрации при автоматизации логина
**Симптом:** Скрипт кликает по гиперссылке "Зарегистрироваться" до завершения логина.
**Причина:** Неточные координаты клика или неправильный порядок действий.
**Решение:** Перенести скриншот формы регистрации в ОТДЕЛЬНУЮ фазу — после завершения всей основной автоматизации запустить приложение заново и сразу перейти на регистрацию.

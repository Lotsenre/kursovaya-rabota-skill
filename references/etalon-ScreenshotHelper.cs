using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Automation;

namespace ScreenshotHelper;

class Program
{
    static readonly string ExePath = @"C:\Users\Ernesto\Desktop\Армяшка\TrainPro\bin\Release\net8.0-windows\TrainPro.exe";
    static readonly string OutDir = @"C:\Users\Ernesto\Desktop\Армяшка\screenshots";
    static readonly string Password = "Password123!";
    static Process? _appProcess;

    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
    [DllImport("user32.dll")] static extern bool SetCursorPos(int X, int Y);
    [DllImport("user32.dll")] static extern void mouse_event(uint f, int dx, int dy, uint d, IntPtr e);
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")] static extern int GetWindowText(IntPtr hWnd, System.Text.StringBuilder lpString, int nMaxCount);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hWnd);

    delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    const uint MOUSEEVENTF_LEFTDOWN = 0x02;
    const uint MOUSEEVENTF_LEFTUP = 0x04;
    const int SW_MINIMIZE = 6;
    const int SW_RESTORE = 9;

    [StructLayout(LayoutKind.Sequential)]
    struct RECT { public int Left, Top, Right, Bottom; }

    static void Main()
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Directory.CreateDirectory(OutDir);
        // Очистить старые скрины
        foreach (var f in Directory.GetFiles(OutDir, "*.png"))
            File.Delete(f);

        Console.WriteLine("=== TrainPro Screenshot Helper v2 ===\n");

        // Свернуть все окна кроме нашего процесса
        MinimizeAllWindows();
        Thread.Sleep(1000);

        Console.WriteLine("1. Запуск TrainPro...");
        _appProcess = Process.Start(new ProcessStartInfo(ExePath)
        {
            WorkingDirectory = Path.GetDirectoryName(ExePath)
        });
        Thread.Sleep(5000);

        try
        {
            DoScreenshots();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"\nFATAL: {ex.Message}\n{ex.StackTrace}");
        }
        finally
        {
            try { _appProcess?.Kill(); } catch { }
        }
    }

    static void DoScreenshots()
    {
        // === [19] Login empty ===
        Log("[19] Окно авторизации (пустая форма)");
        var loginWin = WaitForAppWindow(maxWidth: 600);
        if (loginWin == null) { Log("  FAIL: login not found"); return; }
        BringToFront(loginWin);
        Screenshot(loginWin, "19_login_empty.png");

        // === [20] Login error ===
        Log("[20] Ошибка авторизации");
        TypeInLogin(loginWin, "wronguser", "wrongpass");
        ClickButtonByName(loginWin, "Войти");
        Thread.Sleep(2000);
        Screenshot(loginWin, "20_login_error.png");

        // === Login as HR ===
        Log("--- Логин: petrova.anna (HR) ---");
        TypeInLogin(loginWin, "petrova.anna", Password);
        ClickButtonByName(loginWin, "Войти");
        Thread.Sleep(3000);

        var mainWin = WaitForAppWindow(minWidth: 800);
        if (mainWin == null) { Log("  FAIL: main window"); return; }
        Maximize(mainWin);
        Thread.Sleep(1000);
        mainWin = WaitForAppWindow(minWidth: 800);

        // === [21] Dashboard HR ===
        Log("[21] Дашборд HR-менеджера");
        BringToFront(mainWin);
        Screenshot(mainWin, "21_dashboard_hr.png");

        // === [23] Trainings ===
        Log("[23] Каталог тренингов");
        ClickNavByTooltip(mainWin, "Тренинги");
        Thread.Sleep(1500);
        Screenshot(mainWin, "23_trainings.png");

        // === [24] Trainings filtered ===
        Log("[24] Фильтрация тренингов");
        var edits = mainWin.FindAll(TreeScope.Descendants,
            new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit));
        if (edits.Count > 0)
        {
            try
            {
                if (edits[0].TryGetCurrentPattern(ValuePattern.Pattern, out var vp))
                    ((ValuePattern)vp).SetValue("Leadership");
            }
            catch { }
        }
        Thread.Sleep(1000);
        Screenshot(mainWin, "24_trainings_filter.png");
        // Clear
        if (edits.Count > 0)
        {
            try
            {
                if (edits[0].TryGetCurrentPattern(ValuePattern.Pattern, out var vp))
                    ((ValuePattern)vp).SetValue("");
            }
            catch { }
        }
        Thread.Sleep(500);

        // === [32] Dialog training ===
        Log("[32] Диалог добавления тренинга");
        ClickButtonByName(mainWin, "Добавить");
        Thread.Sleep(1500);
        ScreenshotMainWithDialog(mainWin, "32_dialog_training.png");
        CloseDialog(mainWin);
        Thread.Sleep(500);

        // === [25] Sessions ===
        Log("[25] Список сессий");
        ClickNavByTooltip(mainWin, "Сессии");
        Thread.Sleep(1500);
        Screenshot(mainWin, "25_sessions.png");

        // === [33] Dialog session ===
        Log("[33] Диалог добавления сессии");
        ClickButtonByName(mainWin, "Добавить");
        Thread.Sleep(1500);
        ScreenshotMainWithDialog(mainWin, "33_dialog_session.png");
        CloseDialog(mainWin);
        Thread.Sleep(500);

        // === [26] Registrations (drill-down via double-click DataGrid row) ===
        Log("[26] Участники сессии");
        DoubleClickDataGridRow(mainWin, 0);
        Thread.Sleep(2000);
        Screenshot(mainWin, "26_registrations.png");

        // === [34] Dialog registration ===
        Log("[34] Диалог записи сотрудника");
        ClickButtonByName(mainWin, "Записать");
        Thread.Sleep(1500);
        ScreenshotMainWithDialog(mainWin, "34_dialog_registration.png");
        CloseDialog(mainWin);
        Thread.Sleep(500);

        // === [27] Attendance (click "Посещаемость" button or drill-down) ===
        Log("[27] Посещаемость");
        // Try button first
        if (!ClickButtonByName(mainWin, "Посещаемость"))
        {
            // Double-click first row
            DoubleClickDataGridRow(mainWin, 0);
        }
        Thread.Sleep(2000);
        Screenshot(mainWin, "27_attendance.png");

        // === [37] Dialog attendance ===
        Log("[37] Диалог посещаемости");
        DoubleClickDataGridRow(mainWin, 0);
        Thread.Sleep(1500);
        ScreenshotMainWithDialog(mainWin, "37_dialog_attendance.png");
        CloseDialog(mainWin);
        Thread.Sleep(500);

        // === [28] Plans ===
        Log("[28] Планы обучения");
        ClickNavByTooltip(mainWin, "Планы");
        Thread.Sleep(1500);
        Screenshot(mainWin, "28_plans.png");

        // === [35] Dialog plan ===
        Log("[35] Диалог добавления плана");
        if (!ClickButtonByName(mainWin, "Создать"))
            ClickButtonByName(mainWin, "Добавить");
        Thread.Sleep(1500);
        ScreenshotMainWithDialog(mainWin, "35_dialog_plan.png");
        CloseDialog(mainWin);
        Thread.Sleep(500);

        // === [29] Reports ===
        Log("[29] Формирование отчётов");
        ClickNavByTooltip(mainWin, "Отчёты");
        Thread.Sleep(1500);
        Screenshot(mainWin, "29_reports.png");

        // === Relogin employee ===
        Log("--- Logout -> kozlova.maria (employee) ---");
        ClickLogout(mainWin);
        Thread.Sleep(2500);
        loginWin = WaitForAppWindow(maxWidth: 600);
        if (loginWin != null)
        {
            TypeInLogin(loginWin, "kozlova.maria", Password);
            ClickButtonByName(loginWin, "Войти");
            Thread.Sleep(3000);
            mainWin = WaitForAppWindow(minWidth: 800);
            if (mainWin != null) { Maximize(mainWin); Thread.Sleep(1000); mainWin = WaitForAppWindow(minWidth: 800); }
        }

        // === [22] Dashboard employee ===
        Log("[22] Дашборд сотрудника");
        if (mainWin != null)
        {
            BringToFront(mainWin);
            ClickNavByTooltip(mainWin, "Dashboard");
            Thread.Sleep(1500);
            Screenshot(mainWin, "22_dashboard_employee.png");
        }

        // === Relogin admin ===
        Log("--- Logout -> admin ---");
        if (mainWin != null) ClickLogout(mainWin);
        Thread.Sleep(2500);
        loginWin = WaitForAppWindow(maxWidth: 600);
        if (loginWin != null)
        {
            TypeInLogin(loginWin, "admin", Password);
            ClickButtonByName(loginWin, "Войти");
            Thread.Sleep(3000);
            mainWin = WaitForAppWindow(minWidth: 800);
            if (mainWin != null) { Maximize(mainWin); Thread.Sleep(1000); mainWin = WaitForAppWindow(minWidth: 800); }
        }

        // === [38] Dashboard admin ===
        Log("[38] Дашборд администратора");
        if (mainWin != null)
        {
            BringToFront(mainWin);
            Screenshot(mainWin, "38_dashboard_admin.png");
        }

        // === [31] Users ===
        Log("[31] Управление пользователями");
        if (mainWin != null)
        {
            ClickNavByTooltip(mainWin, "Пользователи");
            Thread.Sleep(1500);
            Screenshot(mainWin, "31_users.png");
        }

        // === [36] Dialog user ===
        Log("[36] Диалог добавления пользователя");
        if (mainWin != null)
        {
            ClickButtonByName(mainWin, "Добавить");
            Thread.Sleep(1500);
            ScreenshotMainWithDialog(mainWin, "36_dialog_user.png");
            SendEscape();
        }

        // === Summary ===
        Console.WriteLine("\n=== Готово ===");
        var files = Directory.GetFiles(OutDir, "*.png")
            .Where(f => !Path.GetFileName(f).StartsWith("_"))
            .OrderBy(f => f).ToArray();
        Console.WriteLine($"Скриншотов: {files.Length}");
        foreach (var f in files)
            Console.WriteLine($"  {Path.GetFileName(f)} ({new FileInfo(f).Length / 1024} KB)");
    }

    // ======================================================================
    // Window management
    // ======================================================================

    static void MinimizeAllWindows()
    {
        // Send Win+D to show desktop
        Log("Свернуть все окна...");
        System.Windows.Forms.SendKeys.SendWait("^{ESC}"); // just in case
        Thread.Sleep(200);

        // Minimize all visible windows except our process
        var myPid = (uint)Process.GetCurrentProcess().Id;
        EnumWindows((hwnd, _) =>
        {
            if (IsWindowVisible(hwnd))
            {
                GetWindowThreadProcessId(hwnd, out uint pid);
                if (pid != myPid)
                    ShowWindow(hwnd, SW_MINIMIZE);
            }
            return true;
        }, IntPtr.Zero);
    }

    static AutomationElement? WaitForAppWindow(int timeoutSec = 15, int minWidth = 0, int maxWidth = int.MaxValue)
    {
        if (_appProcess == null) return null;
        var pid = _appProcess.Id;
        for (int i = 0; i < timeoutSec * 5; i++)
        {
            var root = AutomationElement.RootElement;
            var windows = root.FindAll(TreeScope.Children,
                new PropertyCondition(AutomationElement.ProcessIdProperty, pid));
            foreach (AutomationElement w in windows)
            {
                try
                {
                    var r = w.Current.BoundingRectangle;
                    if (r.Width >= minWidth && r.Width <= maxWidth && r.Height > 100)
                        return w;
                }
                catch { }
            }
            Thread.Sleep(200);
        }
        return null;
    }

    static void BringToFront(AutomationElement win)
    {
        var hwnd = new IntPtr(win.Current.NativeWindowHandle);
        SetForegroundWindow(hwnd);
        Thread.Sleep(500);
    }

    static void Maximize(AutomationElement win)
    {
        try
        {
            if (win.TryGetCurrentPattern(WindowPattern.Pattern, out var p))
                ((WindowPattern)p).SetWindowVisualState(WindowVisualState.Maximized);
        }
        catch { }
        Thread.Sleep(500);
    }

    // ======================================================================
    // Input
    // ======================================================================

    static void TypeInLogin(AutomationElement loginWin, string username, string password)
    {
        var edits = loginWin.FindAll(TreeScope.Descendants,
            new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit));
        Log($"  Edits found: {edits.Count}");

        // Set username
        if (edits.Count >= 1)
        {
            try
            {
                edits[0].SetFocus();
                Thread.Sleep(200);
                if (edits[0].TryGetCurrentPattern(ValuePattern.Pattern, out var vp))
                    ((ValuePattern)vp).SetValue(username);
                Log($"  Username: {username}");
            }
            catch (Exception ex) { Log($"  Username error: {ex.Message}"); }
        }

        // WPF PasswordBox: Tab from username, clear with backspaces, then type via SendKeys
        try
        {
            if (edits.Count >= 1) edits[0].SetFocus();
            Thread.Sleep(200);
            System.Windows.Forms.SendKeys.SendWait("{TAB}");
            Thread.Sleep(300);
            // Clear existing password with 30 backspaces
            for (int i = 0; i < 30; i++)
                System.Windows.Forms.SendKeys.SendWait("{BACKSPACE}");
            Thread.Sleep(200);
            // Escape special chars for SendKeys: + ^ % ~ { } ( ) need braces
            var escaped = password
                .Replace("{", "{{}").Replace("}", "{}}")
                .Replace("+", "{+}").Replace("^", "{^}")
                .Replace("%", "{%}").Replace("~", "{~}")
                .Replace("(", "{(}").Replace(")", "{)}");
            System.Windows.Forms.SendKeys.SendWait(escaped);
            Thread.Sleep(300);
            Log($"  Password: cleared + typed via SendKeys");
        }
        catch (Exception ex) { Log($"  Password SendKeys error: {ex.Message}"); }
    }

    static bool ClickButtonByName(AutomationElement parent, string nameContains)
    {
        try
        {
            var buttons = parent.FindAll(TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button));

            foreach (AutomationElement btn in buttons)
            {
                var name = btn.Current.Name ?? "";
                if (name.IndexOf(nameContains, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Invoke(btn);
                    Log($"  Click: {name}");
                    return true;
                }
            }

            // Check child text blocks
            foreach (AutomationElement btn in buttons)
            {
                var texts = btn.FindAll(TreeScope.Children,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Text));
                foreach (AutomationElement t in texts)
                {
                    var tn = t.Current.Name ?? "";
                    if (tn.IndexOf(nameContains, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Invoke(btn);
                        Log($"  Click (child): {nameContains}");
                        return true;
                    }
                }
            }
        }
        catch (Exception ex) { Log($"  ClickButton error: {ex.Message}"); }
        Log($"  Button '{nameContains}' not found");
        return false;
    }

    static void ClickNavByTooltip(AutomationElement mainWin, string tooltip)
    {
        try
        {
            var buttons = mainWin.FindAll(TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button));
            foreach (AutomationElement btn in buttons)
            {
                var name = btn.Current.Name ?? "";
                var help = btn.Current.HelpText ?? "";
                if (name.IndexOf(tooltip, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    help.IndexOf(tooltip, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Invoke(btn);
                    Log($"  Nav: {tooltip}");
                    return;
                }
            }
            Log($"  Nav '{tooltip}' not found");
        }
        catch (Exception ex) { Log($"  Nav error: {ex.Message}"); }
    }

    static void ClickLogout(AutomationElement mainWin)
    {
        // Find button by HelpText (ToolTip) "Выйти"
        try
        {
            var buttons = mainWin.FindAll(TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button));
            foreach (AutomationElement btn in buttons)
            {
                var help = btn.Current.HelpText ?? "";
                if (help.Contains("Выйти"))
                {
                    Invoke(btn);
                    Log("  Logout: clicked via HelpText");
                    return;
                }
            }
        }
        catch { }

        // Fallback: click the red icon at top-right (after avatar)
        var r = mainWin.Current.BoundingRectangle;
        NativeClick((int)(r.Right - 20), (int)(r.Top + 50));
        Log("  Logout: native click fallback");
    }

    static void Invoke(AutomationElement el)
    {
        if (el.TryGetCurrentPattern(InvokePattern.Pattern, out var p))
        {
            ((InvokePattern)p).Invoke();
        }
        else
        {
            // Native click
            var r = el.Current.BoundingRectangle;
            NativeClick((int)(r.X + r.Width / 2), (int)(r.Y + r.Height / 2));
        }
    }

    static void NativeClick(int x, int y)
    {
        SetCursorPos(x, y);
        Thread.Sleep(50);
        mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, IntPtr.Zero);
        Thread.Sleep(30);
        mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, IntPtr.Zero);
    }

    static void NativeDoubleClick(int x, int y)
    {
        SetCursorPos(x, y);
        Thread.Sleep(50);
        mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, IntPtr.Zero);
        Thread.Sleep(20);
        mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, IntPtr.Zero);
        Thread.Sleep(50);
        mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, IntPtr.Zero);
        Thread.Sleep(20);
        mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, IntPtr.Zero);
    }

    static void DoubleClickDataGridRow(AutomationElement parent, int rowIndex)
    {
        try
        {
            // Find DataGrid
            var dg = parent.FindFirst(TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.DataGrid));

            if (dg == null)
            {
                // Try Table or List
                dg = parent.FindFirst(TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Table));
                dg ??= parent.FindFirst(TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.List));
            }

            if (dg != null)
            {
                var rows = dg.FindAll(TreeScope.Children,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.DataItem));

                if (rows.Count == 0)
                {
                    rows = dg.FindAll(TreeScope.Children,
                        new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.ListItem));
                }

                if (rows.Count > rowIndex)
                {
                    var r = rows[rowIndex].Current.BoundingRectangle;
                    int cx = (int)(r.X + r.Width / 3);  // Left-center
                    int cy = (int)(r.Y + r.Height / 2);
                    BringToFront(parent);
                    Thread.Sleep(300);
                    NativeDoubleClick(cx, cy);
                    Log($"  DoubleClick row {rowIndex} at ({cx},{cy})");
                    return;
                }
                Log($"  DataGrid: {rows.Count} rows, need index {rowIndex}");
            }
            else
            {
                Log("  No DataGrid/Table/List found");
            }
        }
        catch (Exception ex) { Log($"  DoubleClick error: {ex.Message}"); }
    }

    static void SendEscape()
    {
        // Try clicking "Отмена" or "✕" button to close overlay dialog
        // (ESC doesn't work for overlay dialogs in this WPF app)
        System.Windows.Forms.SendKeys.SendWait("{ESC}");
        Thread.Sleep(500);
    }

    static void CloseDialog(AutomationElement mainWin)
    {
        // Try "Отмена" button first, then "✕"
        if (!ClickButtonByName(mainWin, "Отмена"))
        {
            ClickButtonByName(mainWin, "✕");
        }
        Thread.Sleep(1000);
    }

    // ======================================================================
    // Screenshot
    // ======================================================================

    static void Screenshot(AutomationElement win, string filename)
    {
        Thread.Sleep(300);
        BringToFront(win);
        Thread.Sleep(500);

        var hwnd = new IntPtr(win.Current.NativeWindowHandle);
        GetWindowRect(hwnd, out RECT rect);
        int w = rect.Right - rect.Left;
        int h = rect.Bottom - rect.Top;
        if (w <= 0 || h <= 0) { Log($"  Bad rect: {w}x{h}"); return; }

        using var bmp = new Bitmap(w, h);
        using var g = Graphics.FromImage(bmp);
        g.CopyFromScreen(rect.Left, rect.Top, 0, 0, new Size(w, h));
        bmp.Save(Path.Combine(OutDir, filename), ImageFormat.Png);
        Log($"  -> {filename} ({w}x{h})");
        DumpElements(win, filename);
    }

    static void ScreenshotMainWithDialog(AutomationElement mainWin, string filename)
    {
        // Screenshot the main window (which shows the dialog overlay)
        Thread.Sleep(300);
        BringToFront(mainWin);
        Thread.Sleep(500);
        Screenshot(mainWin, filename);
    }

    // ======================================================================
    // UI Element Dump
    // ======================================================================

    static void DumpElements(AutomationElement win, string screenshotName)
    {
        var hwnd = new IntPtr(win.Current.NativeWindowHandle);
        GetWindowRect(hwnd, out RECT winRect);
        int winX = winRect.Left, winY = winRect.Top;

        var dumpDir = Path.Combine(OutDir, "..", "_analysis", "ui_dump");
        Directory.CreateDirectory(dumpDir);

        var elements = new System.Collections.Generic.List<string>();
        WalkTree(win, winX, winY, elements, 0, 6);

        var jsonName = screenshotName.Replace(".png", ".json");
        var jsonPath = Path.Combine(dumpDir, jsonName);
        File.WriteAllText(jsonPath, "[\n" + string.Join(",\n", elements) + "\n]", System.Text.Encoding.UTF8);
        Log($"  UI dump: {elements.Count} elements -> {jsonName}");
    }

    static void WalkTree(AutomationElement el, int winX, int winY,
        System.Collections.Generic.List<string> results, int depth, int maxDepth)
    {
        if (depth > maxDepth) return;
        try
        {
            var r = el.Current.BoundingRectangle;
            if (r.Width <= 0 || r.Height <= 0) return;

            var name = (el.Current.Name ?? "").Replace("\"", "\\\"").Replace("\n", " ");
            if (name.Length > 80) name = name[..80];
            var type = el.Current.ControlType.ProgrammaticName.Replace("ControlType.", "");
            var autoId = el.Current.AutomationId ?? "";
            var cls = el.Current.ClassName ?? "";
            int rx = (int)r.X - winX, ry = (int)r.Y - winY;
            int w = (int)r.Width, h = (int)r.Height;
            int cx = rx + w / 2, cy = ry + h / 2;

            results.Add($"  {{\"type\":\"{type}\",\"autoId\":\"{autoId}\",\"name\":\"{name}\",\"class\":\"{cls}\"," +
                         $"\"rx\":{rx},\"ry\":{ry},\"w\":{w},\"h\":{h},\"cx\":{cx},\"cy\":{cy},\"depth\":{depth}}}");

            var children = el.FindAll(TreeScope.Children, Condition.TrueCondition);
            foreach (AutomationElement child in children)
                WalkTree(child, winX, winY, results, depth + 1, maxDepth);
        }
        catch { }
    }

    static void Log(string msg) => Console.WriteLine(msg);
}

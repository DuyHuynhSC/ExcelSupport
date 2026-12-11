using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using ExcelSupport.Models;
using ExcelSupport.Services;
using ExcelSupport.ViewModels;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using ExcelWindow = Microsoft.Office.Interop.Excel.Window;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using WpfApp = System.Windows.Application;

namespace ExcelSupport.Host
{
    public class TabBarPaneInfo
    {
        public int WindowHwnd { get; set; }
        public CustomTaskPane Pane { get; set; } = null!;
        public WorkbookTabBarHostControl HostControl { get; set; } = null!;
    }

    public static class WorkbookTabBarRegistry
    {
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindow(IntPtr hWnd);

        private static readonly List<TabBarPaneInfo> _panes = new List<TabBarPaneInfo>();
        private static readonly HashSet<int> _closingWindowHwnds = new HashSet<int>();
        private static readonly object _lock = new object();
        private static bool _isToggling = false;

        public static event Action<bool>? VisibilityChanged;

        static WorkbookTabBarRegistry()
        {
            WorkbookTabBarSettingsService.SettingsChanged += OnSettingsChanged;
        }

        private static void OnSettingsChanged(WorkbookTabBarSettings settings)
        {
            ApplyLayoutSettings(settings);
            WpfApp.Current?.Dispatcher.BeginInvoke(new Action(() =>
            {
                AddInEvents.MainViewModel?.RefreshTabDisplayNames();
            }));
        }

        private static int CalculatePaneHeight(double tabHeight)
        {
            int h = (int)Math.Round(tabHeight) + 6;
            if (h < 34) return 34;
            if (h > 56) return 56;
            return h;
        }

        public static bool IsTabBarVisible
        {
            get
            {
                var info = GetPaneInfoForActiveWindow();
                if (info == null) return AppSettings.IsWorkbookTabBarAutoOpen;
                try
                {
                    return info.Pane.Visible;
                }
                catch
                {
                    return false;
                }
            }
        }

        private static TabBarPaneInfo? GetPaneInfoForActiveWindow()
        {
            try
            {
                var app = (ExcelApp)ExcelDnaUtil.Application;
                ExcelWindow? activeWindow = null;
                try
                {
                    activeWindow = app.ActiveWindow;
                    if (activeWindow == null) return null;

                    int activeHwnd = activeWindow.Hwnd;

                    lock (_lock)
                    {
                        CleanUpDeadPanes();

                        foreach (var info in _panes)
                        {
                            if (info.WindowHwnd == activeHwnd)
                            {
                                return info;
                            }
                        }
                    }
                }
                finally
                {
                    if (activeWindow != null) Marshal.ReleaseComObject(activeWindow);
                }
            }
            catch { }

            return null;
        }

        private static void CleanUpDeadPanes()
        {
            for (int i = _panes.Count - 1; i >= 0; i--)
            {
                var item = _panes[i];
                bool isDead = false;
                try
                {
                    if (!IsWindow((IntPtr)item.WindowHwnd) || _closingWindowHwnds.Contains(item.WindowHwnd))
                    {
                        isDead = true;
                    }
                }
                catch
                {
                    isDead = true;
                }

                if (isDead)
                {
                    _panes.RemoveAt(i);
                }
            }
        }

        private static bool IsWindowAliveInExcel(int hwnd)
        {
            if (hwnd == 0 || !IsWindow((IntPtr)hwnd)) return false;

            try
            {
                var app = (ExcelApp)ExcelDnaUtil.Application;
                Microsoft.Office.Interop.Excel.Windows? windows = null;
                try
                {
                    windows = app.Windows;
                    if (windows == null) return false;

                    int count = windows.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        ExcelWindow? win = null;
                        try
                        {
                            win = windows[i];
                            if (win != null && win.Hwnd == hwnd)
                            {
                                return true;
                            }
                        }
                        catch { }
                        finally
                        {
                            if (win != null) Marshal.ReleaseComObject(win);
                        }
                    }
                }
                finally
                {
                    if (windows != null) Marshal.ReleaseComObject(windows);
                }
            }
            catch { }

            return false;
        }

        public static CustomTaskPane? EnsureCreatedForWindow(ExcelWindow? window, TaskPaneViewModel? viewModel)
        {
            if (window == null) return null;
            int hwnd = 0;
            try
            {
                hwnd = window.Hwnd;
            }
            catch
            {
                return null;
            }

            lock (_lock)
            {
                CleanUpDeadPanes();

                foreach (var info in _panes)
                {
                    if (info.WindowHwnd == hwnd)
                    {
                        if (viewModel != null)
                        {
                            info.HostControl.BindViewModel(viewModel);
                        }
                        return info.Pane;
                    }
                }
            }

            try
            {
                var hostControl = new WorkbookTabBarHostControl();
                if (viewModel != null)
                {
                    hostControl.BindViewModel(viewModel);
                }

                var newPane = CustomTaskPaneFactory.CreateCustomTaskPane(hostControl, " ", window);
                if (newPane != null)
                {
                    var settings = WorkbookTabBarSettingsService.Current;
                    newPane.DockPosition = settings.DockBottom
                        ? MsoCTPDockPosition.msoCTPDockPositionBottom
                        : MsoCTPDockPosition.msoCTPDockPositionTop;
                    newPane.Height = CalculatePaneHeight(settings.TabHeight);

                    newPane.VisibleStateChange += ctp =>
                    {
                        if (_isToggling) return;
                        try
                        {
                            bool isVisible = ctp.Visible;
                            if (isVisible)
                            {
                                AppSettings.IsWorkbookTabBarAutoOpen = true;
                                VisibilityChanged?.Invoke(true);
                                return;
                            }

                            lock (_lock)
                            {
                                if (_closingWindowHwnds.Contains(hwnd) || !IsWindow((IntPtr)hwnd))
                                {
                                    CleanUpDeadPanes();
                                    return;
                                }
                            }

                            ExcelAsyncUtil.QueueAsMacro(() =>
                            {
                                if (_isToggling) return;

                                lock (_lock)
                                {
                                    if (_closingWindowHwnds.Contains(hwnd))
                                    {
                                        CleanUpDeadPanes();
                                        return;
                                    }
                                }

                                if (!IsWindowAliveInExcel(hwnd))
                                {
                                    lock (_lock)
                                    {
                                        CleanUpDeadPanes();
                                    }
                                    return;
                                }

                                try
                                {
                                    if (!ctp.Visible)
                                    {
                                        AppSettings.IsWorkbookTabBarAutoOpen = false;
                                        VisibilityChanged?.Invoke(false);
                                        HideAllPanes();
                                    }
                                }
                                catch { }
                            });
                        }
                        catch { }
                    };

                    lock (_lock)
                    {
                        _panes.Add(new TabBarPaneInfo
                        {
                            WindowHwnd = hwnd,
                            Pane = newPane,
                            HostControl = hostControl
                        });
                    }

                    return newPane;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error creating WorkbookTabBar for window {hwnd}: {ex.Message}");
            }

            return null;
        }

        public static CustomTaskPane? EnsureCreatedForActiveWindow(TaskPaneViewModel? viewModel)
        {
            try
            {
                var app = (ExcelApp)ExcelDnaUtil.Application;
                ExcelWindow? activeWindow = null;
                try
                {
                    activeWindow = app.ActiveWindow;
                    if (activeWindow != null)
                    {
                        return EnsureCreatedForWindow(activeWindow, viewModel);
                    }
                }
                finally
                {
                    if (activeWindow != null) Marshal.ReleaseComObject(activeWindow);
                }
            }
            catch { }

            return null;
        }

        public static void ToggleTabBar(TaskPaneViewModel viewModel, bool show)
        {
            _isToggling = true;
            try
            {
                AppSettings.IsWorkbookTabBarAutoOpen = show;

                if (show)
                {
                    try
                    {
                        var app = (ExcelApp)ExcelDnaUtil.Application;
                        Microsoft.Office.Interop.Excel.Windows? windows = null;
                        try
                        {
                            windows = app.Windows;
                            if (windows != null)
                            {
                                int count = windows.Count;
                                for (int i = 1; i <= count; i++)
                                {
                                    ExcelWindow? win = null;
                                    try
                                    {
                                        win = windows[i];
                                        if (win != null)
                                        {
                                            bool isWinVisible = false;
                                            try { isWinVisible = win.Visible; } catch { isWinVisible = true; }

                                            if (isWinVisible)
                                            {
                                                var pane = EnsureCreatedForWindow(win, viewModel);
                                                if (pane != null && !pane.Visible)
                                                {
                                                    pane.Visible = true;
                                                }
                                            }
                                        }
                                    }
                                    catch { }
                                    finally
                                    {
                                        if (win != null) Marshal.ReleaseComObject(win);
                                    }
                                }
                            }
                        }
                        finally
                        {
                            if (windows != null) Marshal.ReleaseComObject(windows);
                        }
                    }
                    catch { }

                    lock (_lock)
                    {
                        CleanUpDeadPanes();
                        foreach (var info in _panes)
                        {
                            try
                            {
                                if (!info.Pane.Visible)
                                {
                                    info.Pane.Visible = true;
                                }
                                info.HostControl.RefreshHeaderRemoval();
                            }
                            catch { }
                        }
                    }
                }
                else
                {
                    HideAllPanesInternal();
                }

                VisibilityChanged?.Invoke(show);
            }
            finally
            {
                _isToggling = false;
            }
        }

        public static void ToggleTabBarAuto()
        {
            if (AddInEvents.MainViewModel != null)
            {
                bool newVisibleState = !IsTabBarVisible;
                ToggleTabBar(AddInEvents.MainViewModel, newVisibleState);
            }
        }

        public static void HideAllPanes()
        {
            _isToggling = true;
            try
            {
                AppSettings.IsWorkbookTabBarAutoOpen = false;
                HideAllPanesInternal();
                VisibilityChanged?.Invoke(false);
            }
            finally
            {
                _isToggling = false;
            }
        }

        private static void HideAllPanesInternal()
        {
            lock (_lock)
            {
                CleanUpDeadPanes();
                foreach (var info in _panes)
                {
                    try
                    {
                        if (info.Pane.Visible)
                        {
                            info.Pane.Visible = false;
                        }
                    }
                    catch { }
                }
            }
        }

        public static void ApplyLayoutSettings(WorkbookTabBarSettings settings)
        {
            if (settings == null) return;

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                var targetDock = settings.DockBottom
                    ? MsoCTPDockPosition.msoCTPDockPositionBottom
                    : MsoCTPDockPosition.msoCTPDockPositionTop;
                int targetHeight = CalculatePaneHeight(settings.TabHeight);

                lock (_lock)
                {
                    CleanUpDeadPanes();
                    foreach (var info in _panes)
                    {
                        try
                        {
                            if (info.Pane.DockPosition != targetDock)
                            {
                                info.Pane.DockPosition = targetDock;
                            }
                            if (info.Pane.Height != targetHeight)
                            {
                                info.Pane.Height = targetHeight;
                            }
                            info.HostControl.RefreshHeaderRemoval();
                        }
                        catch { }
                    }
                }
            });
        }

        public static void AutoRestoreForWindow(ExcelWindow? window, TaskPaneViewModel? viewModel)
        {
            if (!AppSettings.IsWorkbookTabBarAutoOpen || window == null) return;

            try
            {
                bool isWinVisible = false;
                try { isWinVisible = window.Visible; } catch { isWinVisible = true; }
                if (!isWinVisible) return;

                var pane = EnsureCreatedForWindow(window, viewModel);
                if (pane != null && !pane.Visible)
                {
                    pane.Visible = true;
                    VisibilityChanged?.Invoke(true);
                }
                RefreshActivePaneHeaderRemoval(window);
            }
            catch { }
        }

        public static void AutoRestoreForActiveWindow(TaskPaneViewModel? viewModel)
        {
            if (!AppSettings.IsWorkbookTabBarAutoOpen) return;

            try
            {
                var pane = EnsureCreatedForActiveWindow(viewModel);
                if (pane != null && !pane.Visible)
                {
                    pane.Visible = true;
                    VisibilityChanged?.Invoke(true);
                }
                var activeInfo = GetPaneInfoForActiveWindow();
                activeInfo?.HostControl.RefreshHeaderRemoval();
            }
            catch { }
        }

        private static void RefreshActivePaneHeaderRemoval(ExcelWindow? window)
        {
            if (window == null) return;
            try
            {
                int hwnd = window.Hwnd;
                lock (_lock)
                {
                    foreach (var info in _panes)
                    {
                        if (info.WindowHwnd == hwnd)
                        {
                            info.HostControl.RefreshHeaderRemoval();
                            break;
                        }
                    }
                }
            }
            catch { }
        }

        public static void OnWorkbookBeforeClose(ExcelWorkbook? wb)
        {
            if (wb == null) return;
            try
            {
                string wbName = "";
                try { wbName = wb.Name; } catch { }

                var windows = wb.Windows;
                if (windows != null)
                {
                    int count = windows.Count;
                    var hwnds = new List<int>();
                    for (int i = 1; i <= count; i++)
                    {
                        ExcelWindow? win = null;
                        try
                        {
                            win = windows[i];
                            if (win != null)
                            {
                                hwnds.Add(win.Hwnd);
                            }
                        }
                        catch { }
                        finally
                        {
                            if (win != null) Marshal.ReleaseComObject(win);
                        }
                    }
                    Marshal.ReleaseComObject(windows);

                    lock (_lock)
                    {
                        foreach (var h in hwnds)
                        {
                            _closingWindowHwnds.Add(h);
                        }
                    }

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        lock (_lock)
                        {
                            bool stillOpen = false;
                            if (!string.IsNullOrEmpty(wbName))
                            {
                                try
                                {
                                    var app = (ExcelApp)ExcelDnaUtil.Application;
                                    var workbooks = app.Workbooks;
                                    if (workbooks != null)
                                    {
                                        try
                                        {
                                            int wbCount = workbooks.Count;
                                            for (int j = 1; j <= wbCount; j++)
                                            {
                                                ExcelWorkbook? openWb = null;
                                                try
                                                {
                                                    openWb = workbooks[j];
                                                    if (openWb != null && string.Equals(openWb.Name, wbName, StringComparison.OrdinalIgnoreCase))
                                                    {
                                                        stillOpen = true;
                                                        break;
                                                    }
                                                }
                                                catch { }
                                                finally
                                                {
                                                    if (openWb != null) Marshal.ReleaseComObject(openWb);
                                                }
                                            }
                                        }
                                        finally
                                        {
                                            Marshal.ReleaseComObject(workbooks);
                                        }
                                    }
                                }
                                catch { }
                            }

                            if (stillOpen)
                            {
                                foreach (var h in hwnds)
                                {
                                    _closingWindowHwnds.Remove(h);
                                }
                            }
                            else
                            {
                                CleanUpDeadPanes();
                                foreach (var h in hwnds)
                                {
                                    _closingWindowHwnds.Remove(h);
                                }
                            }
                        }
                    });
                }
            }
            catch { }
        }

        public static void DetachAll()
        {
            lock (_lock)
            {
                foreach (var info in _panes.ToArray())
                {
                    try
                    {
                        info.Pane.Visible = false;
                        info.Pane.Delete();
                    }
                    catch { }
                }
                _panes.Clear();
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelSupport.Models;
using ExcelSupport.Services;
using ExcelSupport.ViewModels;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using ExcelWindow = Microsoft.Office.Interop.Excel.Window;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using WpfApp = System.Windows.Application;

namespace ExcelSupport.Host
{
    public static class WorkbookTabBarRegistry
    {
        #region Win32 APIs

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WINDOWPOS
        {
            public IntPtr hwnd;
            public IntPtr hwndInsertAfter;
            public int x;
            public int y;
            public int cx;
            public int cy;
            public uint flags;
        }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsZoomed(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern IntPtr FindWindowEx(IntPtr parentHandle, IntPtr childAfter, string? className, string? windowTitle);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern int MapWindowPoints(IntPtr hWndFrom, IntPtr hWndTo, ref POINT lpPoints, uint cPoints);

        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        private const int WM_SHOWWINDOW = 0x0018;
        private const int WM_WINDOWPOSCHANGING = 0x0046;
        private const int WM_WINDOWPOSCHANGED = 0x0047;
        private const uint WM_SIZE = 0x0005;
        private const uint SWP_NOSIZE = 0x0001;
        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOZORDER = 0x0004;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint GW_HWNDPREV = 3;

        #endregion

        private sealed class XlDeskWatcher : NativeWindow
        {
            private readonly TabBarWindowHost _owner;
            private int _lastAppliedX = int.MinValue;
            private int _lastAppliedY = int.MinValue;
            private int _lastAppliedCx = int.MinValue;
            private int _lastAppliedCy = int.MinValue;

            public int AppliedOffsetTop { get; private set; }
            public int AppliedReducedHeight { get; private set; }

            public XlDeskWatcher(TabBarWindowHost owner)
            {
                _owner = owner;
            }

            public void ResetAppliedBounds()
            {
                _lastAppliedX = int.MinValue;
                _lastAppliedY = int.MinValue;
                _lastAppliedCx = int.MinValue;
                _lastAppliedCy = int.MinValue;
            }

            public void RecordDirectLayout(int x, int y, int cx, int cy, int offsetTop, int reducedHeight)
            {
                _lastAppliedX = x;
                _lastAppliedY = y;
                _lastAppliedCx = cx;
                _lastAppliedCy = cy;
                AppliedOffsetTop = offsetTop;
                AppliedReducedHeight = reducedHeight;
            }

            protected override void WndProc(ref Message m)
            {
                if (m.Msg == WM_WINDOWPOSCHANGING && m.LParam != IntPtr.Zero && _owner.IsVisible && !_owner.IsDetaching)
                {
                    try
                    {
                        var wp = Marshal.PtrToStructure<WINDOWPOS>(m.LParam);
                        int barH = CalculateBarHeight(WorkbookTabBarSettingsService.Current.TabHeight);

                        bool hasGeometryChange = ((wp.flags & SWP_NOMOVE) == 0 || (wp.flags & SWP_NOSIZE) == 0);
                        if (hasGeometryChange && wp.cx > 0 && wp.cy > barH + 20)
                        {
                            // Chống trừ lặp khi chính hệ thống vừa cập nhật tọa độ này
                            if (wp.x != _lastAppliedX || wp.y != _lastAppliedY || wp.cx != _lastAppliedCx || wp.cy != _lastAppliedCy)
                            {
                                bool dockBottom = WorkbookTabBarSettingsService.Current.DockBottom;
                                int offsetTop = dockBottom ? 0 : barH;
                                wp.y += offsetTop;
                                wp.cy = Math.Max(20, wp.cy - barH);

                                RecordDirectLayout(wp.x, wp.y, wp.cx, wp.cy, offsetTop, barH);
                                Marshal.StructureToPtr(wp, m.LParam, true);
                            }
                        }
                    }
                    catch { }
                }

                base.WndProc(ref m);

                if (m.Msg == WM_WINDOWPOSCHANGED || m.Msg == WM_SHOWWINDOW)
                {
                    _owner.SyncBarPositionFromXlDesk();
                }
            }
        }

        private sealed class TabBarWindowHost
        {
            public int WindowHwnd { get; set; }
            public IntPtr MainHwnd { get; set; }
            public IntPtr XlDeskHwnd { get; set; }
            public WorkbookTabBarHostControl HostControl { get; set; } = null!;
            public XlDeskWatcher Watcher { get; set; } = null!;
            public bool IsVisible { get; set; }
            public bool IsDetaching { get; set; }
            private bool _isSyncing;

            public void SyncBarPositionFromXlDesk()
            {
                if (_isSyncing) return;
                _isSyncing = true;
                try
                {
                    if (IsDetaching || !IsWindow(MainHwnd) || !IsWindow(XlDeskHwnd))
                    {
                        HostControl.PositionBar(0, 0, 0, 0, false, IntPtr.Zero);
                        return;
                    }

                    // Tự động ẩn khi Excel vào Backstage View (File) hoặc XLDESK bị ẩn
                    if (!IsVisible || !IsWindowVisible(XlDeskHwnd))
                    {
                        HostControl.PositionBar(0, 0, 0, 0, false, IntPtr.Zero);
                        return;
                    }

                    // Nếu XLDESK vừa mới hiện mà chưa được trừ khoảng trống cho TabBar -> đẩy ngay
                    if (Watcher.AppliedReducedHeight == 0)
                    {
                        ForceExcelRelayout(this);
                        return;
                    }

                    if (!GetWindowRect(XlDeskHwnd, out RECT deskRect)) return;

                    var topLeft = new POINT { X = deskRect.Left, Y = deskRect.Top };
                    MapWindowPoints(IntPtr.Zero, MainHwnd, ref topLeft, 1);

                    int deskW = deskRect.Right - deskRect.Left;
                    int deskH = deskRect.Bottom - deskRect.Top;
                    int barH = CalculateBarHeight(WorkbookTabBarSettingsService.Current.TabHeight);
                    bool dockBottom = WorkbookTabBarSettingsService.Current.DockBottom;

                    int barX = topLeft.X;
                    int barY = dockBottom ? (topLeft.Y + deskH) : (topLeft.Y - barH);

                    // Đặt ngay trước XLDESK trong Z-order để không đè lên popup/Backstage của Excel
                    IntPtr prevSibling = GetWindow(XlDeskHwnd, GW_HWNDPREV);
                    if (prevSibling == HostControl.Handle)
                    {
                        prevSibling = IntPtr.Zero; // Đã ở đúng vị trí Z-order -> giữ nguyên
                    }

                    HostControl.PositionBar(barX, barY, deskW, barH, true, prevSibling);
                }
                catch { }
                finally
                {
                    _isSyncing = false;
                }
            }

            public void DisposeHost()
            {
                IsDetaching = true;
                IsVisible = false;
                try { Watcher?.ReleaseHandle(); } catch { }
                try
                {
                    if (!HostControl.IsDisposed)
                    {
                        HostControl.PositionBar(0, 0, 0, 0, false, IntPtr.Zero);
                        HostControl.Dispose();
                    }
                }
                catch { }
            }
        }

        private static readonly List<TabBarWindowHost> _hosts = new List<TabBarWindowHost>();
        private static readonly HashSet<int> _closingWindowHwnds = new HashSet<int>();
        private static readonly object _lock = new object();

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

        private static int CalculateBarHeight(double tabHeight)
        {
            int h = (int)Math.Round(tabHeight) + 2;
            if (h < 28) return 28;
            if (h > 48) return 48;
            return h;
        }

        public static bool IsTabBarVisible
        {
            get
            {
                var info = GetHostForActiveWindow();
                if (info == null) return AppSettings.IsWorkbookTabBarAutoOpen;
                return info.IsVisible;
            }
        }

        private static TabBarWindowHost? GetHostForActiveWindow()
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
                        CleanUpDeadHosts();
                        foreach (var info in _hosts)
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

        private static void CleanUpDeadHosts()
        {
            for (int i = _hosts.Count - 1; i >= 0; i--)
            {
                var item = _hosts[i];
                bool isDead = false;
                try
                {
                    if (!IsWindow(item.MainHwnd) || !IsWindow(item.XlDeskHwnd) || _closingWindowHwnds.Contains(item.WindowHwnd))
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
                    item.DisposeHost();
                    _hosts.RemoveAt(i);
                }
            }
        }

        private static TabBarWindowHost? EnsureCreatedForWindow(ExcelWindow? window, TaskPaneViewModel? viewModel)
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

            if (hwnd == 0) return null;
            IntPtr mainHwnd = new IntPtr(hwnd);

            lock (_lock)
            {
                CleanUpDeadHosts();
                foreach (var existing in _hosts)
                {
                    if (existing.WindowHwnd == hwnd)
                    {
                        if (viewModel != null)
                        {
                            existing.HostControl.BindViewModel(viewModel);
                        }
                        return existing;
                    }
                }
            }

            try
            {
                IntPtr xlDeskHwnd = FindWindowEx(mainHwnd, IntPtr.Zero, "XLDESK", null);
                if (xlDeskHwnd == IntPtr.Zero) return null;

                var hostControl = new WorkbookTabBarHostControl();
                hostControl.AttachToExcelWindow(mainHwnd);
                if (viewModel != null)
                {
                    hostControl.BindViewModel(viewModel);
                }

                var info = new TabBarWindowHost
                {
                    WindowHwnd = hwnd,
                    MainHwnd = mainHwnd,
                    XlDeskHwnd = xlDeskHwnd,
                    HostControl = hostControl,
                    IsVisible = false
                };

                var watcher = new XlDeskWatcher(info);
                watcher.AssignHandle(xlDeskHwnd);
                info.Watcher = watcher;

                lock (_lock)
                {
                    _hosts.Add(info);
                }

                return info;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error creating WorkbookTabBar host for window {hwnd}: {ex.Message}");
                return null;
            }
        }

        private static void ForceExcelRelayout(TabBarWindowHost info)
        {
            if (!IsWindow(info.MainHwnd) || !IsWindow(info.XlDeskHwnd)) return;

            try
            {
                if (!GetWindowRect(info.XlDeskHwnd, out RECT deskRect)) return;

                var topLeft = new POINT { X = deskRect.Left, Y = deskRect.Top };
                MapWindowPoints(IntPtr.Zero, info.MainHwnd, ref topLeft, 1);

                int curX = topLeft.X;
                int curY = topLeft.Y;
                int curW = deskRect.Right - deskRect.Left;
                int curH = deskRect.Bottom - deskRect.Top;

                if (curW <= 0 || curH <= 0) return;

                int origY = curY - info.Watcher.AppliedOffsetTop;
                int origH = curH + info.Watcher.AppliedReducedHeight;

                if (info.IsVisible)
                {
                    int barH = CalculateBarHeight(WorkbookTabBarSettingsService.Current.TabHeight);
                    bool dockBottom = WorkbookTabBarSettingsService.Current.DockBottom;
                    int newOffsetTop = dockBottom ? 0 : barH;
                    int newY = origY + newOffsetTop;
                    int newH = Math.Max(20, origH - barH);

                    info.Watcher.RecordDirectLayout(curX, newY, curW, newH, newOffsetTop, barH);
                    SetWindowPos(info.XlDeskHwnd, IntPtr.Zero, curX, newY, curW, newH, SWP_NOZORDER | SWP_NOACTIVATE);
                }
                else
                {
                    info.Watcher.RecordDirectLayout(curX, origY, curW, origH, 0, 0);
                    SetWindowPos(info.XlDeskHwnd, IntPtr.Zero, curX, origY, curW, origH, SWP_NOZORDER | SWP_NOACTIVATE);
                }

                info.SyncBarPositionFromXlDesk();
            }
            catch { }
        }

        public static void ToggleTabBar(TaskPaneViewModel viewModel, bool show)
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
                                            var host = EnsureCreatedForWindow(win, viewModel);
                                            if (host != null && !host.IsVisible)
                                            {
                                                host.IsVisible = true;
                                                ForceExcelRelayout(host);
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
                    CleanUpDeadHosts();
                    foreach (var info in _hosts)
                    {
                        if (!info.IsVisible)
                        {
                            info.IsVisible = true;
                            ForceExcelRelayout(info);
                        }
                    }
                }
            }
            else
            {
                HideAllHostsInternal();
            }

            VisibilityChanged?.Invoke(show);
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
            AppSettings.IsWorkbookTabBarAutoOpen = false;
            HideAllHostsInternal();
            VisibilityChanged?.Invoke(false);
        }

        private static void HideAllHostsInternal()
        {
            lock (_lock)
            {
                CleanUpDeadHosts();
                foreach (var info in _hosts)
                {
                    if (info.IsVisible)
                    {
                        info.IsVisible = false;
                        info.HostControl.PositionBar(0, 0, 0, 0, false, IntPtr.Zero);
                        ForceExcelRelayout(info);
                    }
                }
            }
        }

        public static void ApplyLayoutSettings(WorkbookTabBarSettings settings)
        {
            if (settings == null) return;

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                lock (_lock)
                {
                    CleanUpDeadHosts();
                    foreach (var info in _hosts)
                    {
                        if (info.IsVisible)
                        {
                            ForceExcelRelayout(info);
                        }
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

                var host = EnsureCreatedForWindow(window, viewModel);
                if (host != null && !host.IsVisible)
                {
                    host.IsVisible = true;
                    ForceExcelRelayout(host);
                    VisibilityChanged?.Invoke(true);
                }
            }
            catch { }
        }

        public static void AutoRestoreForActiveWindow(TaskPaneViewModel? viewModel)
        {
            if (!AppSettings.IsWorkbookTabBarAutoOpen) return;

            try
            {
                var app = (ExcelApp)ExcelDnaUtil.Application;
                ExcelWindow? activeWindow = null;
                try
                {
                    activeWindow = app.ActiveWindow;
                    if (activeWindow != null)
                    {
                        AutoRestoreForWindow(activeWindow, viewModel);
                    }
                }
                finally
                {
                    if (activeWindow != null) Marshal.ReleaseComObject(activeWindow);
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
                                CleanUpDeadHosts();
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
                foreach (var info in _hosts.ToArray())
                {
                    if (info.IsVisible)
                    {
                        info.IsVisible = false;
                        ForceExcelRelayout(info);
                    }
                    info.DisposeHost();
                }
                _hosts.Clear();
            }
        }
    }
}

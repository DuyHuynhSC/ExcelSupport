using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using ExcelSupport.ViewModels;
using ExcelSupport.Views;
using WpfApp = System.Windows.Application;
using WpfShutdownMode = System.Windows.ShutdownMode;

namespace ExcelSupport.Host
{
    [ComVisible(true)]
    [Guid("B8E4F29A-7C1D-4E53-9A0B-3F6D2E81C4A7")]
    [ProgId("ExcelSupport.WorkbookTabBarHostControl")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class WorkbookTabBarHostControl : UserControl
    {
        #region Win32 Native Helpers (Chặn WM_WINDOWPOSCHANGING để bung full khung)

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
        private static extern IntPtr GetParent(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern int MapWindowPoints(IntPtr hWndFrom, IntPtr hWndTo, ref POINT lpPoints, uint cPoints);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        private const int WM_WINDOWPOSCHANGING = 0x0046;
        private const uint SWP_NOSIZE = 0x0001;
        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_NOOWNERZORDER = 0x0200;

        private sealed class FullClientWindowWatcher : NativeWindow
        {
            protected override void WndProc(ref Message m)
            {
                if (m.Msg == WM_WINDOWPOSCHANGING && m.LParam != IntPtr.Zero)
                {
                    try
                    {
                        var wp = Marshal.PtrToStructure<WINDOWPOS>(m.LParam);
                        IntPtr parent = GetParent(Handle);
                        if (parent != IntPtr.Zero && GetClientRect(parent, out RECT rc))
                        {
                            int pw = rc.Right - rc.Left;
                            int ph = rc.Bottom - rc.Top;
                            if (pw > 0 && ph > 0)
                            {
                                wp.x = 0;
                                wp.y = 0;
                                wp.cx = pw;
                                wp.cy = ph;
                                wp.flags &= ~(SWP_NOMOVE | SWP_NOSIZE);
                                Marshal.StructureToPtr(wp, m.LParam, true);
                            }
                        }
                    }
                    catch { }
                }

                base.WndProc(ref m);
            }
        }

        #endregion

        public ElementHost? Host { get; private set; }
        public WorkbookTabBarControl? WpfView { get; private set; }

        private readonly Dictionary<IntPtr, FullClientWindowWatcher> _watchers = new Dictionary<IntPtr, FullClientWindowWatcher>();
        private System.Windows.Forms.Timer? _layoutRetryTimer;
        private int _retryCount;
        private bool _isAdjusting;

        public WorkbookTabBarHostControl()
        {
            // Giữ constructor tối giản tuyệt đối để COM CoCreateInstance luôn thành công
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            InitializeBridge();
            StartLayoutRetry();
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible)
            {
                StartLayoutRetry();
            }
        }

        protected override void OnSizeChanged(EventArgs e)
        {
            base.OnSizeChanged(e);
            if (Visible && !_isAdjusting)
            {
                BeginInvoke(new Action(() => ApplyFullClientExpansion()));
            }
        }

        public void RefreshHeaderRemoval()
        {
            if (!IsHandleCreated || IsDisposed) return;
            try
            {
                BeginInvoke(new Action(StartLayoutRetry));
            }
            catch { }
        }

        private void StartLayoutRetry()
        {
            if (!IsHandleCreated || IsDisposed) return;

            ApplyFullClientExpansion();

            if (_layoutRetryTimer == null)
            {
                _layoutRetryTimer = new System.Windows.Forms.Timer { Interval = 80 };
                _layoutRetryTimer.Tick += (_, _) =>
                {
                    if (IsDisposed || !IsHandleCreated || !Visible || _retryCount >= 15)
                    {
                        _layoutRetryTimer?.Stop();
                        return;
                    }

                    _retryCount++;
                    bool adjusted = ApplyFullClientExpansion();
                    if (!adjusted && _watchers.Count > 0 && _retryCount >= 4)
                    {
                        _layoutRetryTimer?.Stop();
                    }
                };
            }

            _retryCount = 0;
            _layoutRetryTimer.Stop();
            _layoutRetryTimer.Start();
        }

        private bool ApplyFullClientExpansion()
        {
            if (!IsHandleCreated || IsDisposed || !Visible || _isAdjusting) return false;

            _isAdjusting = true;
            bool anyAdjusted = false;
            try
            {
                IntPtr curr = Handle;
                for (int level = 0; level < 6 && curr != IntPtr.Zero; level++)
                {
                    string currClass = GetWindowClassName(curr);
                    if (currClass.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0 &&
                        currClass.IndexOf("MsoCommandBarDock", StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        break;
                    }

                    IntPtr parent = GetParent(curr);
                    if (parent == IntPtr.Zero) break;

                    string parentClass = GetWindowClassName(parent);
                    if (parentClass.IndexOf("MsoCommandBarDock", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        string.Equals(parentClass, "XLMAIN", StringComparison.OrdinalIgnoreCase))
                    {
                        break;
                    }

                    if (GetClientRect(parent, out RECT parentRc) && GetWindowRect(curr, out RECT currRc))
                    {
                        int pw = parentRc.Right - parentRc.Left;
                        int ph = parentRc.Bottom - parentRc.Top;

                        var topLeft = new POINT { X = currRc.Left, Y = currRc.Top };
                        MapWindowPoints(IntPtr.Zero, parent, ref topLeft, 1);

                        int currW = currRc.Right - currRc.Left;
                        int currH = currRc.Bottom - currRc.Top;

                        bool needsExpand = pw > 0 && ph > 0 &&
                            (topLeft.Y > 0 || topLeft.X > 0 || currH < ph - 1 || currW < pw - 1);

                        bool isPaneLayer =
                            parentClass.IndexOf("MsoWorkPane", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            parentClass.IndexOf("NUIPane", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            parentClass.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0;

                        if (needsExpand || isPaneLayer)
                        {
                            if (!_watchers.ContainsKey(curr))
                            {
                                var watcher = new FullClientWindowWatcher();
                                watcher.AssignHandle(curr);
                                _watchers[curr] = watcher;
                            }
                        }

                        if (needsExpand)
                        {
                            SetWindowPos(curr, IntPtr.Zero, 0, 0, pw, ph, SWP_NOACTIVATE | SWP_NOOWNERZORDER);
                            if (curr == Handle)
                            {
                                Bounds = new Rectangle(0, 0, pw, ph);
                            }
                            anyAdjusted = true;
                        }
                    }

                    curr = parent;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ApplyFullClientExpansion error: {ex.Message}");
            }
            finally
            {
                _isAdjusting = false;
            }

            return anyAdjusted;
        }

        private static string GetWindowClassName(IntPtr hWnd)
        {
            if (hWnd == IntPtr.Zero) return string.Empty;
            var sb = new StringBuilder(64);
            GetClassName(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        private void InitializeBridge()
        {
            if (Host != null) return;

            try
            {
                if (WpfApp.Current == null)
                {
                    new WpfApp
                    {
                        ShutdownMode = WpfShutdownMode.OnExplicitShutdown
                    };
                }

                Host = new ElementHost
                {
                    Dock = DockStyle.Fill,
                    TabStop = false
                };

                WpfView = new WorkbookTabBarControl
                {
                    DataContext = AddInEvents.MainViewModel
                };

                Host.Child = WpfView;
                Controls.Add(Host);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi khởi tạo giao diện WPF trong WorkbookTabBar: {ex.Message}",
                                "Workbook Tab Bar", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void BindViewModel(TaskPaneViewModel? viewModel)
        {
            if (WpfView != null && viewModel != null)
            {
                WpfView.DataContext = viewModel;
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_layoutRetryTimer != null)
                {
                    _layoutRetryTimer.Stop();
                    _layoutRetryTimer.Dispose();
                    _layoutRetryTimer = null;
                }

                foreach (var watcher in _watchers.Values)
                {
                    try { watcher.ReleaseHandle(); } catch { }
                }
                _watchers.Clear();

                Host?.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}

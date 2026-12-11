using System;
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
        #region Win32 Native Helpers (Ẩn tiêu đề CustomTaskPane & bung full khung)

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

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

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsChild(IntPtr hWndParent, IntPtr hWnd);

        private const int SW_HIDE = 0;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_NOOWNERZORDER = 0x0200;

        private sealed class PaneParentWatcher : NativeWindow
        {
            private readonly Action _onLayoutChanged;

            public PaneParentWatcher(Action onLayoutChanged)
            {
                _onLayoutChanged = onLayoutChanged;
            }

            protected override void WndProc(ref Message m)
            {
                base.WndProc(ref m);
                // WM_SIZE (0x0005) hoặc WM_WINDOWPOSCHANGED (0x0047)
                if (m.Msg == 0x0005 || m.Msg == 0x0047)
                {
                    _onLayoutChanged();
                }
            }
        }

        #endregion

        public ElementHost? Host { get; private set; }
        public WorkbookTabBarControl? WpfView { get; private set; }

        private PaneParentWatcher? _parentWatcher;
        private IntPtr _watchedParentHwnd = IntPtr.Zero;
        private bool _isAdjusting;

        public WorkbookTabBarHostControl()
        {
            // Giữ constructor tối giản tuyệt đối để COM CoCreateInstance luôn thành công
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            InitializeBridge();
            QueueHeaderRemoval();
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible)
            {
                QueueHeaderRemoval();
            }
        }

        protected override void OnSizeChanged(EventArgs e)
        {
            base.OnSizeChanged(e);
            if (Visible && !_isAdjusting)
            {
                QueueHeaderRemoval();
            }
        }

        private void QueueHeaderRemoval()
        {
            if (!IsHandleCreated || IsDisposed) return;
            try
            {
                BeginInvoke(new Action(RefreshHeaderRemoval));
            }
            catch { }
        }

        public void RefreshHeaderRemoval()
        {
            if (!IsHandleCreated || IsDisposed || _isAdjusting) return;

            _isAdjusting = true;
            try
            {
                IntPtr hExpandTarget = IntPtr.Zero;
                IntPtr hExpandParent = IntPtr.Zero;

                IntPtr curr = Handle;
                for (int level = 0; level < 4 && curr != IntPtr.Zero; level++)
                {
                    IntPtr parent = GetParent(curr);
                    if (parent == IntPtr.Zero) break;

                    if (GetWindowRect(curr, out var currRect))
                    {
                        var pt = new POINT { X = currRect.Left, Y = currRect.Top };
                        MapWindowPoints(IntPtr.Zero, parent, ref pt, 1);

                        var cls = new StringBuilder(64);
                        GetClassName(parent, cls, cls.Capacity);
                        string parentClass = cls.ToString();

                        bool isMsoContainer = parentClass.IndexOf("MsoWorkPane", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                              parentClass.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0;

                        if (pt.Y >= 12 || (isMsoContainer && pt.Y > 2))
                        {
                            hExpandTarget = curr;
                            hExpandParent = parent;
                            break;
                        }
                    }

                    curr = parent;
                }

                if (hExpandTarget == IntPtr.Zero || hExpandParent == IntPtr.Zero) return;

                if (_watchedParentHwnd != hExpandParent)
                {
                    _parentWatcher?.ReleaseHandle();
                    _parentWatcher = new PaneParentWatcher(QueueHeaderRemoval);
                    _parentWatcher.AssignHandle(hExpandParent);
                    _watchedParentHwnd = hExpandParent;
                }

                // Ẩn toàn bộ cửa sổ tiêu đề anh em (header "Workbook Tabs" + nút đóng X của pane)
                EnumChildWindows(hExpandParent, (child, _) =>
                {
                    if (child == hExpandTarget || GetParent(child) != hExpandParent) return true;
                    if (IsChild(child, Handle)) return true;

                    bool shouldHide = false;
                    var cls = new StringBuilder(64);
                    GetClassName(child, cls, cls.Capacity);
                    string childClass = cls.ToString();

                    if (childClass.IndexOf("NetUIHWND", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        childClass.IndexOf("NUIPane", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        childClass.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        shouldHide = true;
                    }
                    else if (GetWindowRect(child, out var childRect))
                    {
                        var pt = new POINT { X = childRect.Left, Y = childRect.Top };
                        MapWindowPoints(IntPtr.Zero, hExpandParent, ref pt, 1);
                        if (pt.Y < 10)
                        {
                            shouldHide = true;
                        }
                    }

                    if (shouldHide)
                    {
                        ShowWindow(child, SW_HIDE);
                    }
                    return true;
                }, IntPtr.Zero);

                // Bung container chứa UserControl phủ kín 100% vùng client của CustomTaskPane
                if (GetClientRect(hExpandParent, out var rc))
                {
                    int w = Math.Max(0, rc.Right - rc.Left);
                    int h = Math.Max(0, rc.Bottom - rc.Top);
                    if (w > 0 && h > 0)
                    {
                        SetWindowPos(hExpandTarget, IntPtr.Zero, 0, 0, w, h, SWP_NOACTIVATE | SWP_NOOWNERZORDER);
                        if (hExpandTarget == Handle && (Width != w || Height != h))
                        {
                            Bounds = new Rectangle(0, 0, w, h);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"RefreshHeaderRemoval error: {ex.Message}");
            }
            finally
            {
                _isAdjusting = false;
            }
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
                try { _parentWatcher?.ReleaseHandle(); } catch { }
                _parentWatcher = null;
                _watchedParentHwnd = IntPtr.Zero;
                Host?.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}

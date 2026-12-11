using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using ExcelSupport.ViewModels;
using ExcelSupport.Views;
using WpfApp = System.Windows.Application;
using WpfShutdownMode = System.Windows.ShutdownMode;

namespace ExcelSupport.Host
{
    public class WorkbookTabBarHostControl : UserControl
    {
        #region Win32 Child Window Helpers

        [DllImport("user32.dll")]
        private static extern IntPtr SetParent(IntPtr hWndChild, IntPtr hWndNewParent);

        [DllImport("user32.dll", EntryPoint = "GetWindowLong")]
        private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtr")]
        private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "SetWindowLong")]
        private static extern int SetWindowLong32(IntPtr hWnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")]
        private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private const int GWL_STYLE = -16;
        private const long WS_CHILD = 0x40000000L;
        private const long WS_VISIBLE = 0x10000000L;
        private const long WS_CLIPSIBLINGS = 0x04000000L;
        private const long WS_CLIPCHILDREN = 0x02000000L;
        private const long WS_POPUP = 0x80000000L;
        private const long WS_CAPTION = 0x00C00000L;
        private const long WS_THICKFRAME = 0x00040000L;

        private const int SW_HIDE = 0;
        private const int SW_SHOWNOACTIVATE = 4;
        private const uint SWP_NOZORDER = 0x0004;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_SHOWWINDOW = 0x0040;
        private const uint SWP_NOOWNERZORDER = 0x0200;

        private static long GetWindowStyle(IntPtr hWnd)
        {
            return IntPtr.Size == 8
                ? GetWindowLongPtr64(hWnd, GWL_STYLE).ToInt64()
                : GetWindowLong32(hWnd, GWL_STYLE);
        }

        private static void SetWindowStyle(IntPtr hWnd, long style)
        {
            if (IntPtr.Size == 8)
                SetWindowLongPtr64(hWnd, GWL_STYLE, new IntPtr(style));
            else
                SetWindowLong32(hWnd, GWL_STYLE, unchecked((int)style));
        }

        #endregion

        public ElementHost? Host { get; private set; }
        public WorkbookTabBarControl? WpfView { get; private set; }

        public WorkbookTabBarHostControl()
        {
            TabStop = false;
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            InitializeBridge();
        }

        public void AttachToExcelWindow(IntPtr xlMainHwnd)
        {
            if (xlMainHwnd == IntPtr.Zero || IsDisposed) return;

            if (!IsHandleCreated)
            {
                CreateControl();
            }

            long style = GetWindowStyle(Handle);
            style &= ~(WS_POPUP | WS_CAPTION | WS_THICKFRAME);
            style |= WS_CHILD | WS_CLIPSIBLINGS | WS_CLIPCHILDREN;
            SetWindowStyle(Handle, style);

            SetParent(Handle, xlMainHwnd);
        }

        public void PositionBar(int x, int y, int width, int height, bool visible, IntPtr insertAfterHwnd)
        {
            if (!IsHandleCreated || IsDisposed) return;

            if (!visible || width <= 0 || height <= 0)
            {
                ShowWindow(Handle, SW_HIDE);
                return;
            }

            uint flags = SWP_NOACTIVATE | SWP_SHOWWINDOW | SWP_NOOWNERZORDER;
            if (insertAfterHwnd == IntPtr.Zero)
            {
                flags |= SWP_NOZORDER;
            }

            SetWindowPos(Handle, insertAfterHwnd, x, y, width, height, flags);
            Bounds = new Rectangle(x, y, width, height);
            ShowWindow(Handle, SW_SHOWNOACTIVATE);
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
                Host?.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}

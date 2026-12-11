using System;
using System.Runtime.InteropServices;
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
        public ElementHost? Host { get; private set; }
        public WorkbookTabBarControl? WpfView { get; private set; }

        public WorkbookTabBarHostControl()
        {
            // Giữ constructor tối giản tuyệt đối để COM CoCreateInstance luôn thành công
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            InitializeBridge();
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

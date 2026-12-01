using System;
using System.Diagnostics;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using ExcelSupport.Models;
using ExcelSupport.Services;
using WpfClipboard = System.Windows.Clipboard;
using WpfKeyEventArgs = System.Windows.Input.KeyEventArgs;

namespace ExcelSupport.Views
{
    public partial class RedmineQaSummaryDialog : Window
    {
        public static readonly DependencyProperty IsDarkThemeProperty =
            DependencyProperty.Register(
                nameof(IsDarkTheme),
                typeof(bool),
                typeof(RedmineQaSummaryDialog),
                new PropertyMetadata(false));

        public bool IsDarkTheme
        {
            get => (bool)GetValue(IsDarkThemeProperty);
            set => SetValue(IsDarkThemeProperty, value);
        }

        private static RedmineQaSummaryDialog? _currentInstance;

        private ProjectProfile _profile;
        private RedmineQaSearchResult? _lastResult;

        public RedmineQaSummaryDialog(ProjectProfile profile, string keyword, bool isDarkTheme)
        {
            InitializeComponent();
            _profile = profile;
            IsDarkTheme = isDarkTheme;

            txtProfileInfo.Text = $"[{profile.Name}]";
            txtKeyword.Text = keyword?.Trim() ?? string.Empty;

            Loaded += async (s, e) => await RunSearchAsync();
            Closed += (s, e) =>
            {
                if (ReferenceEquals(_currentInstance, this))
                {
                    _currentInstance = null;
                }
            };
        }

        public static void ShowWindow(ProjectProfile profile, string keyword, bool isDarkTheme = false)
        {
            try
            {
                if (_currentInstance != null && _currentInstance.IsLoaded)
                {
                    _currentInstance._profile = profile;
                    _currentInstance.IsDarkTheme = isDarkTheme;
                    _currentInstance.txtProfileInfo.Text = $"[{profile.Name}]";
                    _currentInstance.txtKeyword.Text = keyword?.Trim() ?? string.Empty;
                    _currentInstance.Activate();
                    _ = _currentInstance.RunSearchAsync();
                    return;
                }

                var dlg = new RedmineQaSummaryDialog(profile, keyword, isDarkTheme);
                try
                {
                    IntPtr excelHwnd = ExcelDna.Integration.ExcelDnaUtil.WindowHandle;
                    if (excelHwnd == IntPtr.Zero)
                    {
                        excelHwnd = Process.GetCurrentProcess().MainWindowHandle;
                    }
                    if (excelHwnd != IntPtr.Zero)
                    {
                        new WindowInteropHelper(dlg).Owner = excelHwnd;
                    }
                }
                catch { }

                _currentInstance = dlg;
                dlg.Show();
                dlg.Activate();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineQaSummaryDialog.ShowWindow] Error: {ex.Message}");
            }
        }

        private async Task RunSearchAsync()
        {
            string kw = txtKeyword.Text.Trim();
            if (string.IsNullOrWhiteSpace(kw))
            {
                pnlError.Visibility = Visibility.Visible;
                txtErrorMsg.Text = LocalizationService.Get("Redmine_MsgEmptyKeyword");
                return;
            }

            try
            {
                btnSearch.IsEnabled = false;
                btnOpenRedmine.IsEnabled = false;
                btnCopySummary.IsEnabled = false;
                pnlLoading.Visibility = Visibility.Visible;
                pnlError.Visibility = Visibility.Collapsed;
                txtEmptyResult.Visibility = Visibility.Collapsed;
                txtFooterStatus.Text = string.Empty;

                var result = await RedmineService.SearchQaByModuleAsync(_profile.RedmineConnection, kw);
                _lastResult = result;

                if (!result.Success)
                {
                    pnlError.Visibility = Visibility.Visible;
                    txtErrorMsg.Text = result.ErrorMessage;
                    dgIssues.ItemsSource = null;
                    UpdateCounts(0, 0, 0, 0);
                    return;
                }

                UpdateCounts(result.ConfirmedCount, result.FeedbackCount, result.ResolvedCount, result.TotalOpenQaCount);
                dgIssues.ItemsSource = result.Issues;
                txtEmptyResult.Visibility = result.Issues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                btnOpenRedmine.IsEnabled = !string.IsNullOrWhiteSpace(result.RedmineFilterUrl);
                btnCopySummary.IsEnabled = true;
            }
            catch (Exception ex)
            {
                pnlError.Visibility = Visibility.Visible;
                txtErrorMsg.Text = ex.Message;
            }
            finally
            {
                pnlLoading.Visibility = Visibility.Collapsed;
                btnSearch.IsEnabled = true;
            }
        }

        private void UpdateCounts(int confirmed, int feedback, int resolved, int totalOpen)
        {
            txtConfirmedCount.Text = confirmed.ToString();
            txtFeedbackCount.Text = feedback.ToString();
            txtResolvedCount.Text = resolved.ToString();
            txtTotalOpenCount.Text = totalOpen.ToString();
        }

        private async void BtnSearch_Click(object sender, RoutedEventArgs e)
        {
            await RunSearchAsync();
        }

        private async void TxtKeyword_KeyDown(object sender, WpfKeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                e.Handled = true;
                await RunSearchAsync();
            }
        }

        private void DgIssues_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (dgIssues.SelectedItem is RedmineIssueItem item && !string.IsNullOrWhiteSpace(item.IssueUrl))
            {
                OpenUrl(item.IssueUrl);
            }
        }

        private void BtnOpenRedmine_Click(object sender, RoutedEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(_lastResult?.RedmineFilterUrl))
            {
                OpenUrl(_lastResult!.RedmineFilterUrl);
            }
        }

        private void BtnCopySummary_Click(object sender, RoutedEventArgs e)
        {
            if (_lastResult == null || !_lastResult.Success) return;
            try
            {
                string summary = LocalizationService.Get(
                    "Redmine_CopySummaryFormat",
                    _lastResult.Keyword,
                    _lastResult.ConfirmedCount,
                    _lastResult.FeedbackCount,
                    _lastResult.ResolvedCount,
                    _lastResult.TotalOpenQaCount);
                WpfClipboard.SetText(summary);
                txtFooterStatus.Text = LocalizationService.Get("Redmine_MsgCopied");
            }
            catch (Exception ex)
            {
                txtFooterStatus.Text = ex.Message;
            }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }

        private void Window_PreviewKeyDown(object sender, WpfKeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                e.Handled = true;
                Close();
            }
        }

        private static void OpenUrl(string url)
        {
            try
            {
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineQaSummaryDialog.OpenUrl] Error: {ex.Message}");
            }
        }
    }
}

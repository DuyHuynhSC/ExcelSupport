using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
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
        private RedmineMultiModuleSearchResult? _lastResult;

        public RedmineQaSummaryDialog(ProjectProfile profile, IEnumerable<string> keywords, bool isDarkTheme)
        {
            InitializeComponent();
            _profile = profile;
            IsDarkTheme = isDarkTheme;

            txtProfileInfo.Text = $"[{profile.Name}]";
            txtKeyword.Text = FormatKeywordsText(keywords);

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
            var list = string.IsNullOrWhiteSpace(keyword)
                ? new List<string>()
                : new List<string> { keyword.Trim() };
            ShowWindow(profile, list, isDarkTheme);
        }

        public static void ShowWindow(ProjectProfile profile, IEnumerable<string> keywords, bool isDarkTheme = false)
        {
            try
            {
                string formatted = FormatKeywordsText(keywords);

                if (_currentInstance != null && _currentInstance.IsLoaded)
                {
                    _currentInstance._profile = profile;
                    _currentInstance.IsDarkTheme = isDarkTheme;
                    _currentInstance.txtProfileInfo.Text = $"[{profile.Name}]";
                    _currentInstance.txtKeyword.Text = formatted;
                    _currentInstance.Activate();
                    _ = _currentInstance.RunSearchAsync();
                    return;
                }

                var dlg = new RedmineQaSummaryDialog(profile, keywords, isDarkTheme);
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

        private static string FormatKeywordsText(IEnumerable<string>? keywords)
        {
            if (keywords == null) return string.Empty;
            var cleaned = keywords
                .Where(k => !string.IsNullOrWhiteSpace(k))
                .Select(k => k.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase);
            return string.Join(", ", cleaned);
        }

        private async Task RunSearchAsync()
        {
            var keywords = RedmineService.ParseKeywordsInput(txtKeyword.Text);
            if (keywords.Count == 0)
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

                var result = await RedmineService.SearchQaByModulesAsync(_profile.RedmineConnection, keywords);
                _lastResult = result;

                if (!result.Success)
                {
                    pnlError.Visibility = Visibility.Visible;
                    txtErrorMsg.Text = result.ErrorMessage;
                    pnlModuleSummaries.Visibility = Visibility.Collapsed;
                    dgModuleSummaries.ItemsSource = null;
                    dgIssues.ItemsSource = null;
                    UpdateCounts(0, 0, 0, 0);
                    return;
                }

                UpdateCounts(
                    result.TotalConfirmedCount,
                    result.TotalFeedbackCount,
                    result.TotalResolvedCount,
                    result.TotalOpenQaCount);

                if (result.ModuleSummaries.Count > 1)
                {
                    pnlModuleSummaries.Visibility = Visibility.Visible;
                    txtModuleSummaryHeader.Text = LocalizationService.Get(
                        "Redmine_ModuleSummaryHeader",
                        result.ModuleSummaries.Count);
                    dgModuleSummaries.ItemsSource = result.ModuleSummaries;
                    dgModuleSummaries.SelectedItem = null;
                    btnShowAllModules.IsEnabled = false;
                }
                else
                {
                    pnlModuleSummaries.Visibility = Visibility.Collapsed;
                    dgModuleSummaries.ItemsSource = null;
                }

                dgIssues.ItemsSource = result.AllIssues;
                txtEmptyResult.Visibility = result.AllIssues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                btnOpenRedmine.IsEnabled = !string.IsNullOrWhiteSpace(result.PrimaryRedmineFilterUrl);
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

        private void DgModuleSummaries_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_lastResult == null) return;

            if (dgModuleSummaries.SelectedItem is RedmineModuleSummaryItem selected)
            {
                dgIssues.ItemsSource = selected.Issues;
                txtEmptyResult.Visibility = selected.Issues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                btnShowAllModules.IsEnabled = true;
            }
            else
            {
                dgIssues.ItemsSource = _lastResult.AllIssues;
                txtEmptyResult.Visibility = _lastResult.AllIssues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                btnShowAllModules.IsEnabled = false;
            }
        }

        private void BtnShowAllModules_Click(object sender, RoutedEventArgs e)
        {
            if (_lastResult == null) return;
            dgModuleSummaries.SelectedItem = null;
            dgIssues.ItemsSource = _lastResult.AllIssues;
            txtEmptyResult.Visibility = _lastResult.AllIssues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            btnShowAllModules.IsEnabled = false;
        }

        private void DgModuleSummaries_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (dgModuleSummaries.SelectedItem is RedmineModuleSummaryItem selected &&
                !string.IsNullOrWhiteSpace(selected.RedmineFilterUrl))
            {
                OpenUrl(selected.RedmineFilterUrl);
            }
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
            if (dgModuleSummaries.SelectedItem is RedmineModuleSummaryItem selected &&
                !string.IsNullOrWhiteSpace(selected.RedmineFilterUrl))
            {
                OpenUrl(selected.RedmineFilterUrl);
                return;
            }

            if (!string.IsNullOrWhiteSpace(_lastResult?.PrimaryRedmineFilterUrl))
            {
                OpenUrl(_lastResult!.PrimaryRedmineFilterUrl);
            }
        }

        private void BtnCopySummary_Click(object sender, RoutedEventArgs e)
        {
            if (_lastResult == null || !_lastResult.Success) return;
            try
            {
                if (_lastResult.ModuleSummaries.Count <= 1)
                {
                    var single = _lastResult.ModuleSummaries.FirstOrDefault();
                    string kw = single?.ModuleKeyword ?? (_lastResult.Keywords.FirstOrDefault() ?? string.Empty);
                    string summary = LocalizationService.Get(
                        "Redmine_CopySummaryFormat",
                        kw,
                        _lastResult.TotalConfirmedCount,
                        _lastResult.TotalFeedbackCount,
                        _lastResult.TotalResolvedCount,
                        _lastResult.TotalOpenQaCount);
                    WpfClipboard.SetText(summary);
                    txtFooterStatus.Text = LocalizationService.Get("Redmine_MsgCopied");
                }
                else
                {
                    var sb = new StringBuilder();
                    sb.AppendLine("Module\tConfirmed\tFeedback\tResolved\tTotal Open");
                    foreach (var m in _lastResult.ModuleSummaries)
                    {
                        sb.AppendLine($"{m.ModuleKeyword}\t{m.ConfirmedCount}\t{m.FeedbackCount}\t{m.ResolvedCount}\t{m.TotalOpenQaCount}");
                    }
                    WpfClipboard.SetText(sb.ToString().TrimEnd());
                    txtFooterStatus.Text = LocalizationService.Get("Redmine_MsgCopiedTable");
                }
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

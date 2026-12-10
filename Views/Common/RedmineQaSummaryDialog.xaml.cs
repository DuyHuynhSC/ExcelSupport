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
        private bool _hasAppliedDefaultTracker = false;

        private sealed class FilterComboOption<T>
        {
            public T Value { get; set; } = default!;
            public string Label { get; set; } = string.Empty;
            public override string ToString() => Label;
        }

        public RedmineQaSummaryDialog(ProjectProfile profile, IEnumerable<string> keywords, bool isDarkTheme)
        {
            InitializeComponent();
            _profile = profile;
            IsDarkTheme = isDarkTheme;

            InitializeStaticFilterCombos();
            txtProfileInfo.Text = $"[{profile.Name}]";
            txtKeyword.Text = FormatKeywordsText(keywords);

            Loaded += async (s, e) => await InitializeAndSearchAsync();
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
                    _ = _currentInstance.InitializeAndSearchAsync();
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

        private void InitializeStaticFilterCombos()
        {
            cboStatus.ItemsSource = new List<FilterComboOption<RedmineStatusFilter>>
            {
                new FilterComboOption<RedmineStatusFilter> { Value = RedmineStatusFilter.Open, Label = LocalizationService.Get("Redmine_StatusOpen", "Open") },
                new FilterComboOption<RedmineStatusFilter> { Value = RedmineStatusFilter.Closed, Label = LocalizationService.Get("Redmine_StatusClosed", "Closed") },
                new FilterComboOption<RedmineStatusFilter> { Value = RedmineStatusFilter.All, Label = LocalizationService.Get("Redmine_OptAll", "Tất cả") }
            };
            cboStatus.SelectedIndex = 0;

            cboUpdatedRange.ItemsSource = new List<FilterComboOption<int>>
            {
                new FilterComboOption<int> { Value = 0, Label = LocalizationService.Get("Redmine_OptAll", "Tất cả") },
                new FilterComboOption<int> { Value = 7, Label = LocalizationService.Get("Redmine_Days7", "7 ngày") },
                new FilterComboOption<int> { Value = 30, Label = LocalizationService.Get("Redmine_Days30", "30 ngày") },
                new FilterComboOption<int> { Value = 90, Label = LocalizationService.Get("Redmine_Days90", "90 ngày") }
            };
            cboUpdatedRange.SelectedIndex = 0;

            cboPhaseFindBug.ItemsSource = new List<FilterComboOption<string>>
            {
                new FilterComboOption<string> { Value = string.Empty, Label = LocalizationService.Get("Redmine_OptAll", "Tất cả") },
                new FilterComboOption<string> { Value = "8", Label = "Review Detail Design" },
                new FilterComboOption<string> { Value = "11", Label = "UT" },
                new FilterComboOption<string> { Value = "17", Label = "Testing Before Delivery" },
                new FilterComboOption<string> { Value = "29", Label = "Testing of Customer" }
            };
            cboPhaseFindBug.SelectedIndex = 0;

            string allLabel = LocalizationService.Get("Redmine_OptAll", "Tất cả");
            cboTracker.ItemsSource = new List<RedmineLookupItem> { new RedmineLookupItem { Id = 0, Name = allLabel } };
            cboTracker.SelectedIndex = 0;
            cboVersion.ItemsSource = new List<RedmineLookupItem> { new RedmineLookupItem { Id = 0, Name = allLabel } };
            cboVersion.SelectedIndex = 0;
            cboAssignee.ItemsSource = new List<RedmineLookupItem> { new RedmineLookupItem { Id = 0, Name = allLabel } };
            cboAssignee.SelectedIndex = 0;
        }

        private async Task InitializeAndSearchAsync()
        {
            await LoadMetadataAsync(forceRefresh: false);
            await RunSearchAsync();
        }

        private async Task LoadMetadataAsync(bool forceRefresh)
        {
            try
            {
                btnRefreshMeta.IsEnabled = false;
                var meta = await RedmineService.FetchProjectMetadataAsync(_profile.RedmineConnection, forceRefresh);
                string allLabel = LocalizationService.Get("Redmine_OptAll", "Tất cả");

                int? prevTrackerId = (cboTracker.SelectedItem as RedmineLookupItem)?.Id;
                int? prevVersionId = (cboVersion.SelectedItem as RedmineLookupItem)?.Id;
                int? prevAssigneeId = (cboAssignee.SelectedItem as RedmineLookupItem)?.Id;

                var trackers = new List<RedmineLookupItem> { new RedmineLookupItem { Id = 0, Name = allLabel } };
                trackers.AddRange(meta.Trackers);
                cboTracker.ItemsSource = trackers;

                if (!_hasAppliedDefaultTracker)
                {
                    _hasAppliedDefaultTracker = true;
                    string defaultTracker = _profile.RedmineConnection.QaTrackerName?.Trim() ?? string.Empty;
                    var matched = !string.IsNullOrEmpty(defaultTracker)
                        ? trackers.FirstOrDefault(t => string.Equals(t.Name, defaultTracker, StringComparison.OrdinalIgnoreCase))
                        : null;
                    cboTracker.SelectedItem = matched ?? trackers[0];
                }
                else
                {
                    cboTracker.SelectedItem = trackers.FirstOrDefault(t => t.Id == (prevTrackerId ?? 0)) ?? trackers[0];
                }

                var versions = new List<RedmineLookupItem> { new RedmineLookupItem { Id = 0, Name = allLabel } };
                versions.AddRange(meta.Versions);
                cboVersion.ItemsSource = versions;
                cboVersion.SelectedItem = versions.FirstOrDefault(v => v.Id == (prevVersionId ?? 0)) ?? versions[0];

                var assignees = new List<RedmineLookupItem> { new RedmineLookupItem { Id = 0, Name = allLabel } };
                assignees.AddRange(meta.Assignees);
                cboAssignee.ItemsSource = assignees;
                cboAssignee.SelectedItem = assignees.FirstOrDefault(a => a.Id == (prevAssigneeId ?? 0)) ?? assignees[0];
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineQaSummaryDialog.LoadMetadataAsync] Error: {ex.Message}");
            }
            finally
            {
                btnRefreshMeta.IsEnabled = true;
            }
        }

        private async Task RunSearchAsync()
        {
            var keywords = RedmineService.ParseKeywordsInput(txtKeyword.Text);

            try
            {
                SetActionButtonsEnabled(false);
                pnlLoading.Visibility = Visibility.Visible;
                pnlError.Visibility = Visibility.Collapsed;
                txtEmptyResult.Visibility = Visibility.Collapsed;
                txtFooterStatus.Text = string.Empty;

                var selectedTracker = cboTracker.SelectedItem as RedmineLookupItem;
                var selectedStatus = (cboStatus.SelectedItem as FilterComboOption<RedmineStatusFilter>)?.Value ?? RedmineStatusFilter.Open;
                var selectedVersion = cboVersion.SelectedItem as RedmineLookupItem;
                var selectedAssignee = cboAssignee.SelectedItem as RedmineLookupItem;
                int daysBack = (cboUpdatedRange.SelectedItem as FilterComboOption<int>)?.Value ?? 0;
                string phaseFindBugVal = (cboPhaseFindBug.SelectedItem as FilterComboOption<string>)?.Value ?? string.Empty;

                var query = new RedmineIssueQuery
                {
                    TrackerId = (selectedTracker != null && selectedTracker.Id > 0) ? selectedTracker.Id : (int?)null,
                    TrackerName = (selectedTracker != null && selectedTracker.Id > 0) ? selectedTracker.Name : string.Empty,
                    StatusFilter = selectedStatus,
                    VersionId = (selectedVersion != null && selectedVersion.Id > 0) ? selectedVersion.Id : (int?)null,
                    AssigneeId = (selectedAssignee != null && selectedAssignee.Id > 0) ? selectedAssignee.Id : (int?)null,
                    UpdatedSince = daysBack > 0 ? DateTime.Today.AddDays(-daysBack) : (DateTime?)null,
                    PhaseFindBugValue = phaseFindBugVal,
                    ModuleKeywords = keywords
                };

                var result = await RedmineService.SearchIssuesAsync(_profile.RedmineConnection, query);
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
                btnExportNewSheet.IsEnabled = result.AllIssues.Count > 0;
                btnSmartUpsert.IsEnabled = result.AllIssues.Count > 0;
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

        private void SetActionButtonsEnabled(bool enabled)
        {
            btnSearch.IsEnabled = enabled;
            btnOpenRedmine.IsEnabled = enabled;
            btnCopySummary.IsEnabled = enabled;
            btnExportNewSheet.IsEnabled = enabled;
            btnSmartUpsert.IsEnabled = enabled;
        }

        private List<RedmineIssueItem> GetCurrentDisplayedIssues()
        {
            if (dgIssues.ItemsSource is IEnumerable<RedmineIssueItem> items)
            {
                return items.ToList();
            }
            return _lastResult?.AllIssues ?? new List<RedmineIssueItem>();
        }

        private RedmineExcelExportOptions BuildExportOptions()
        {
            var tracker = cboTracker.SelectedItem as RedmineLookupItem;
            string trackerLabel = (tracker != null && tracker.Id > 0) ? tracker.Name : "Issues";
            return new RedmineExcelExportOptions
            {
                HighlightChanges = chkHighlightChanges.IsChecked == true,
                IncludeDescription = chkIncludeDescription.IsChecked == true,
                IncludeInternalNoteColumns = true,
                TrackerLabel = trackerLabel
            };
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

        private async void BtnRefreshMeta_Click(object sender, RoutedEventArgs e)
        {
            await LoadMetadataAsync(forceRefresh: true);
        }

        private async void BtnExportNewSheet_Click(object sender, RoutedEventArgs e)
        {
            var issues = GetCurrentDisplayedIssues();
            if (issues.Count == 0)
            {
                System.Windows.MessageBox.Show(
                    this,
                    LocalizationService.Get("Redmine_MsgNoIssuesFound"),
                    LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            try
            {
                btnExportNewSheet.IsEnabled = false;
                btnSmartUpsert.IsEnabled = false;
                txtFooterStatus.Text = LocalizationService.Get("Redmine_MsgExporting", "Đang xuất dữ liệu ra Sheet Excel...");

                var res = await RedmineExcelExportService.ExportToNewSheetAsync(issues, BuildExportOptions());
                if (!res.Success)
                {
                    txtFooterStatus.Text = res.ErrorMessage;
                    System.Windows.MessageBox.Show(
                        this,
                        res.ErrorMessage,
                        LocalizationService.Get("Common_Notice", "Thông Báo"),
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                string msg = LocalizationService.Get("Redmine_ExportSuccessMsg", res.TargetSheetName, res.InsertedRows);
                txtFooterStatus.Text = msg;
                System.Windows.MessageBox.Show(
                    this,
                    msg,
                    LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                txtFooterStatus.Text = ex.Message;
                System.Windows.MessageBox.Show(
                    this,
                    ex.Message,
                    LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                btnExportNewSheet.IsEnabled = issues.Count > 0;
                btnSmartUpsert.IsEnabled = issues.Count > 0;
            }
        }

        private async void BtnSmartUpsert_Click(object sender, RoutedEventArgs e)
        {
            var issues = GetCurrentDisplayedIssues();
            if (issues.Count == 0)
            {
                System.Windows.MessageBox.Show(
                    this,
                    LocalizationService.Get("Redmine_MsgNoIssuesFound"),
                    LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            string sheetName = RedmineExcelExportService.GetActiveSheetName();
            if (string.IsNullOrWhiteSpace(sheetName)) sheetName = "ActiveSheet";

            var confirm = System.Windows.MessageBox.Show(
                this,
                LocalizationService.Get("Redmine_UpsertConfirmMsg", sheetName, issues.Count),
                LocalizationService.Get("Common_Notice", "Thông Báo"),
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (confirm != MessageBoxResult.Yes) return;

            try
            {
                btnExportNewSheet.IsEnabled = false;
                btnSmartUpsert.IsEnabled = false;
                txtFooterStatus.Text = LocalizationService.Get("Redmine_MsgUpserting", "Đang thực hiện Smart Upsert...");

                var res = await RedmineExcelExportService.SmartUpsertToActiveSheetAsync(issues, BuildExportOptions());
                if (!res.Success)
                {
                    txtFooterStatus.Text = res.ErrorMessage;
                    System.Windows.MessageBox.Show(
                        this,
                        res.ErrorMessage,
                        LocalizationService.Get("Common_Notice", "Thông Báo"),
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                string msg = LocalizationService.Get(
                    "Redmine_UpsertSuccessMsg",
                    res.TargetSheetName,
                    res.UpdatedRows,
                    res.InsertedRows,
                    res.UnchangedRows,
                    res.UpdatedCells);
                txtFooterStatus.Text = msg;
                System.Windows.MessageBox.Show(
                    this,
                    msg,
                    LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                txtFooterStatus.Text = ex.Message;
                System.Windows.MessageBox.Show(
                    this,
                    ex.Message,
                    LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                btnExportNewSheet.IsEnabled = issues.Count > 0;
                btnSmartUpsert.IsEnabled = issues.Count > 0;
            }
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

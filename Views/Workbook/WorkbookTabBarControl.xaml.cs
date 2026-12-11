using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelSupport.Host;
using ExcelSupport.Models;
using ExcelSupport.Services;
using ExcelSupport.ViewModels;
using WpfBrush = System.Windows.Media.Brush;
using WpfColor = System.Windows.Media.Color;
using WpfColorConverter = System.Windows.Media.ColorConverter;
using WpfFontFamily = System.Windows.Media.FontFamily;
using WpfUserControl = System.Windows.Controls.UserControl;

namespace ExcelSupport.Views
{
    public partial class WorkbookTabBarControl : WpfUserControl
    {
        private TaskPaneViewModel? _boundViewModel;
        private bool _isPreviewMode;
        private bool _eventsHooked;

        #region Dependency Properties for Dynamic Styling

        public static readonly DependencyProperty CurrentShapeStyleProperty =
            DependencyProperty.Register(nameof(CurrentShapeStyle), typeof(TabShapeStyle), typeof(WorkbookTabBarControl),
                new PropertyMetadata(TabShapeStyle.Trapezoid));

        public static readonly DependencyProperty CurrentWidthModeProperty =
            DependencyProperty.Register(nameof(CurrentWidthMode), typeof(TabWidthMode), typeof(WorkbookTabBarControl),
                new PropertyMetadata(TabWidthMode.FitToText));

        public static readonly DependencyProperty CurrentMinTabWidthProperty =
            DependencyProperty.Register(nameof(CurrentMinTabWidth), typeof(double), typeof(WorkbookTabBarControl),
                new PropertyMetadata(90.0));

        public static readonly DependencyProperty CurrentMaxTabWidthProperty =
            DependencyProperty.Register(nameof(CurrentMaxTabWidth), typeof(double), typeof(WorkbookTabBarControl),
                new PropertyMetadata(190.0));

        public static readonly DependencyProperty CurrentFixedTabWidthProperty =
            DependencyProperty.Register(nameof(CurrentFixedTabWidth), typeof(double), typeof(WorkbookTabBarControl),
                new PropertyMetadata(145.0));

        public static readonly DependencyProperty CurrentTabHeightProperty =
            DependencyProperty.Register(nameof(CurrentTabHeight), typeof(double), typeof(WorkbookTabBarControl),
                new PropertyMetadata(32.0));

        public static readonly DependencyProperty CurrentTabFontFamilyProperty =
            DependencyProperty.Register(nameof(CurrentTabFontFamily), typeof(WpfFontFamily), typeof(WorkbookTabBarControl),
                new PropertyMetadata(new WpfFontFamily("Segoe UI")));

        public static readonly DependencyProperty CurrentTabFontSizeProperty =
            DependencyProperty.Register(nameof(CurrentTabFontSize), typeof(double), typeof(WorkbookTabBarControl),
                new PropertyMetadata(12.0));

        public static readonly DependencyProperty CurrentActiveTabBoldProperty =
            DependencyProperty.Register(nameof(CurrentActiveTabBold), typeof(bool), typeof(WorkbookTabBarControl),
                new PropertyMetadata(true));

        public static readonly DependencyProperty CurrentShowCloseButtonProperty =
            DependencyProperty.Register(nameof(CurrentShowCloseButton), typeof(bool), typeof(WorkbookTabBarControl),
                new PropertyMetadata(true));

        public TabShapeStyle CurrentShapeStyle
        {
            get => (TabShapeStyle)GetValue(CurrentShapeStyleProperty);
            set => SetValue(CurrentShapeStyleProperty, value);
        }

        public TabWidthMode CurrentWidthMode
        {
            get => (TabWidthMode)GetValue(CurrentWidthModeProperty);
            set => SetValue(CurrentWidthModeProperty, value);
        }

        public double CurrentMinTabWidth
        {
            get => (double)GetValue(CurrentMinTabWidthProperty);
            set => SetValue(CurrentMinTabWidthProperty, value);
        }

        public double CurrentMaxTabWidth
        {
            get => (double)GetValue(CurrentMaxTabWidthProperty);
            set => SetValue(CurrentMaxTabWidthProperty, value);
        }

        public double CurrentFixedTabWidth
        {
            get => (double)GetValue(CurrentFixedTabWidthProperty);
            set => SetValue(CurrentFixedTabWidthProperty, value);
        }

        public double CurrentTabHeight
        {
            get => (double)GetValue(CurrentTabHeightProperty);
            set => SetValue(CurrentTabHeightProperty, value);
        }

        public WpfFontFamily CurrentTabFontFamily
        {
            get => (WpfFontFamily)GetValue(CurrentTabFontFamilyProperty);
            set => SetValue(CurrentTabFontFamilyProperty, value);
        }

        public double CurrentTabFontSize
        {
            get => (double)GetValue(CurrentTabFontSizeProperty);
            set => SetValue(CurrentTabFontSizeProperty, value);
        }

        public bool CurrentActiveTabBold
        {
            get => (bool)GetValue(CurrentActiveTabBoldProperty);
            set => SetValue(CurrentActiveTabBoldProperty, value);
        }

        public bool CurrentShowCloseButton
        {
            get => (bool)GetValue(CurrentShowCloseButtonProperty);
            set => SetValue(CurrentShowCloseButtonProperty, value);
        }

        #endregion

        public WorkbookTabBarControl()
        {
            InitializeComponent();
            DataContextChanged += OnDataContextChanged;
        }

        private void OnControlLoaded(object sender, RoutedEventArgs e)
        {
            if (!_isPreviewMode)
            {
                HookRuntimeEvents();
                ApplyVisualSettings(
                    WorkbookTabBarSettingsService.Current,
                    _boundViewModel?.IsDarkTheme ?? false);
            }
            UpdateScrollButtonsVisibility();
        }

        private void OnControlUnloaded(object sender, RoutedEventArgs e)
        {
            UnhookRuntimeEvents();
        }

        private void OnDataContextChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            if (_isPreviewMode) return;

            if (_boundViewModel != null)
            {
                _boundViewModel.PropertyChanged -= OnViewModelPropertyChanged;
            }

            _boundViewModel = e.NewValue as TaskPaneViewModel;

            if (_boundViewModel != null)
            {
                _boundViewModel.PropertyChanged += OnViewModelPropertyChanged;
                ApplyVisualSettings(WorkbookTabBarSettingsService.Current, _boundViewModel.IsDarkTheme);
            }
        }

        private void HookRuntimeEvents()
        {
            if (_eventsHooked) return;
            WorkbookTabBarSettingsService.SettingsChanged += OnSettingsChanged;
            _eventsHooked = true;
        }

        private void UnhookRuntimeEvents()
        {
            if (!_eventsHooked) return;
            WorkbookTabBarSettingsService.SettingsChanged -= OnSettingsChanged;
            if (_boundViewModel != null)
            {
                _boundViewModel.PropertyChanged -= OnViewModelPropertyChanged;
            }
            _eventsHooked = false;
        }

        private void OnSettingsChanged(WorkbookTabBarSettings settings)
        {
            if (_isPreviewMode) return;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                ApplyVisualSettings(settings, _boundViewModel?.IsDarkTheme ?? false);
            }));
        }

        private void OnViewModelPropertyChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (_isPreviewMode) return;

            if (e.PropertyName == nameof(TaskPaneViewModel.IsDarkTheme))
            {
                ApplyVisualSettings(
                    WorkbookTabBarSettingsService.Current,
                    _boundViewModel?.IsDarkTheme ?? false);
            }
            else if (e.PropertyName == nameof(TaskPaneViewModel.SelectedWorkbook))
            {
                ScrollActiveTabIntoView();
            }
        }

        /// <summary>
        /// Bật chế độ xem trước (Live Preview) cho hộp thoại cài đặt.
        /// </summary>
        public void SetPreviewMode(WorkbookTabBarSettings settings, bool isDarkTheme)
        {
            _isPreviewMode = true;
            UnhookRuntimeEvents();

            var sampleTabs = new ObservableCollection<PreviewTabItem>
            {
                new PreviewTabItem("Jan-sales-report.xlsx", true, settings.HideFileExtension),
                new PreviewTabItem("Feb-sales-report.xlsx", false, settings.HideFileExtension),
                new PreviewTabItem("Mar-sales-report.xlsx", false, settings.HideFileExtension),
                new PreviewTabItem("Apr-sales-report.xlsx", false, settings.HideFileExtension)
            };

            TabsItemsControl.ItemsSource = sampleTabs;
            ApplyVisualSettings(settings, isDarkTheme);
        }

        public void ApplyVisualSettings(WorkbookTabBarSettings settings, bool isDarkTheme)
        {
            if (settings == null) return;

            CurrentShapeStyle = settings.ShapeStyle;
            CurrentWidthMode = settings.WidthMode;
            CurrentMinTabWidth = settings.MinTabWidth;
            CurrentMaxTabWidth = settings.MaxTabWidth;
            CurrentFixedTabWidth = settings.FixedTabWidth;
            CurrentTabHeight = settings.TabHeight;
            CurrentTabFontSize = settings.FontSize;
            CurrentActiveTabBold = settings.ActiveTabBold;
            CurrentShowCloseButton = settings.ShowCloseButton;

            try
            {
                CurrentTabFontFamily = new WpfFontFamily(string.IsNullOrWhiteSpace(settings.FontFamily) ? "Segoe UI" : settings.FontFamily);
            }
            catch
            {
                CurrentTabFontFamily = new WpfFontFamily("Segoe UI");
            }

            RootBarBorder.BorderThickness = settings.DockBottom
                ? new Thickness(0, 1, 0, 0)
                : new Thickness(0, 0, 0, 1);

            if (settings.UseCustomColors)
            {
                ApplyBrush("TabBarBgBrush", settings.BarBackgroundHex, "#F3F4F6");
                ApplyBrush("TabActiveBgBrush", settings.ActiveTabBackgroundHex, "#FFFFFF");
                ApplyBrush("TabActiveFgBrush", settings.ActiveTabForegroundHex, "#111827");
                ApplyBrush("TabActiveAccentBrush", settings.ActiveTabAccentHex, "#217346");
                ApplyBrush("TabInactiveBgBrush", settings.InactiveTabBackgroundHex, "#E5E7EB");
                ApplyBrush("TabInactiveFgBrush", settings.InactiveTabForegroundHex, "#374151");

                var barColor = ParseColorOrDefault(settings.BarBackgroundHex, "#F3F4F6");
                bool isCustomDark = (barColor.R * 0.299 + barColor.G * 0.587 + barColor.B * 0.114) < 128;
                ApplyDerivedThemeBrushes(isCustomDark);
            }
            else if (isDarkTheme)
            {
                ApplyBrush("TabBarBgBrush", "#0F172A", "#0F172A");
                ApplyBrush("TabActiveBgBrush", "#1E293B", "#1E293B");
                ApplyBrush("TabActiveFgBrush", "#F8FAFC", "#F8FAFC");
                ApplyBrush("TabActiveAccentBrush", "#10B981", "#10B981");
                ApplyBrush("TabInactiveBgBrush", "#162032", "#162032");
                ApplyBrush("TabInactiveFgBrush", "#94A3B8", "#94A3B8");
                ApplyDerivedThemeBrushes(true);
                ApplyFocusHighlightOverride(settings.ActiveTabHighlightColorHex);
            }
            else
            {
                ApplyBrush("TabBarBgBrush", "#F3F4F6", "#F3F4F6");
                ApplyBrush("TabActiveBgBrush", "#FFFFFF", "#FFFFFF");
                ApplyBrush("TabActiveFgBrush", "#111827", "#111827");
                ApplyBrush("TabActiveAccentBrush", "#217346", "#217346");
                ApplyBrush("TabInactiveBgBrush", "#E5E7EB", "#E5E7EB");
                ApplyBrush("TabInactiveFgBrush", "#374151", "#374151");
                ApplyDerivedThemeBrushes(false);
                ApplyFocusHighlightOverride(settings.ActiveTabHighlightColorHex);
            }
        }

        private void ApplyFocusHighlightOverride(string? highlightHex)
        {
            if (string.IsNullOrWhiteSpace(highlightHex)) return;

            var focusColor = ParseColorOrDefault(highlightHex, "#A7D7B8");
            var bgBrush = new SolidColorBrush(focusColor);
            bgBrush.Freeze();
            Resources["TabActiveBgBrush"] = bgBrush;

            double lum = focusColor.R * 0.299 + focusColor.G * 0.587 + focusColor.B * 0.114;
            var fgColor = lum < 145
                ? (WpfColor)WpfColorConverter.ConvertFromString("#FFFFFF")
                : (WpfColor)WpfColorConverter.ConvertFromString("#111827");
            var fgBrush = new SolidColorBrush(fgColor);
            fgBrush.Freeze();
            Resources["TabActiveFgBrush"] = fgBrush;

            var accentColor = WpfColor.FromRgb(
                (byte)Math.Max(0, (int)(focusColor.R * 0.65)),
                (byte)Math.Max(0, (int)(focusColor.G * 0.65)),
                (byte)Math.Max(0, (int)(focusColor.B * 0.65)));
            var accentBrush = new SolidColorBrush(accentColor);
            accentBrush.Freeze();
            Resources["TabActiveAccentBrush"] = accentBrush;
        }

        private void ApplyDerivedThemeBrushes(bool isDark)
        {
            if (isDark)
            {
                ApplyBrush("TabBarBorderBrush", "#334155", "#334155");
                ApplyBrush("TabHoverBgBrush", "#263449", "#263449");
                ApplyBrush("TabBorderBrush", "#334155", "#334155");
                ApplyBrush("TabCloseFgBrush", "#94A3B8", "#94A3B8");
                ApplyBrush("MenuBgBrush", "#1E293B", "#1E293B");
                ApplyBrush("MenuFgBrush", "#F8FAFC", "#F8FAFC");
                ApplyBrush("MenuBorderBrush", "#334155", "#334155");
                ApplyBrush("MenuHoverBrush", "#334155", "#334155");
            }
            else
            {
                ApplyBrush("TabBarBorderBrush", "#D1D5DB", "#D1D5DB");
                ApplyBrush("TabHoverBgBrush", "#F9FAFB", "#F9FAFB");
                ApplyBrush("TabBorderBrush", "#CBD5E1", "#CBD5E1");
                ApplyBrush("TabCloseFgBrush", "#64748B", "#64748B");
                ApplyBrush("MenuBgBrush", "#FFFFFF", "#FFFFFF");
                ApplyBrush("MenuFgBrush", "#1E293B", "#1E293B");
                ApplyBrush("MenuBorderBrush", "#CBD5E1", "#CBD5E1");
                ApplyBrush("MenuHoverBrush", "#E2E8F0", "#E2E8F0");
            }
        }

        private void ApplyBrush(string resourceKey, string hex, string fallbackHex)
        {
            var color = ParseColorOrDefault(hex, fallbackHex);
            var brush = new SolidColorBrush(color);
            brush.Freeze();
            Resources[resourceKey] = brush;
        }

        private static WpfColor ParseColorOrDefault(string? hex, string fallbackHex)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(hex))
                {
                    var converted = WpfColorConverter.ConvertFromString(hex!.Trim());
                    if (converted is WpfColor c) return c;
                }
            }
            catch { }

            return (WpfColor)WpfColorConverter.ConvertFromString(fallbackHex);
        }

        private void ScrollActiveTabIntoView()
        {
            if (_boundViewModel?.SelectedWorkbook == null) return;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                try
                {
                    var container = TabsItemsControl.ItemContainerGenerator.ContainerFromItem(_boundViewModel.SelectedWorkbook) as FrameworkElement;
                    container?.BringIntoView();
                }
                catch { }
            }), System.Windows.Threading.DispatcherPriority.Background);
        }

        #region Tab Interactions

        private void OnTabLeftClick(object sender, MouseButtonEventArgs e)
        {
            if (_isPreviewMode) return;
            if (sender is FrameworkElement fe && fe.DataContext is WorkbookNodeViewModel wb)
            {
                _boundViewModel?.ActivateWorkbookCommand.Execute(wb);
            }
        }

        private void OnTabMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (_isPreviewMode) return;
            if (e.ChangedButton == MouseButton.Middle &&
                sender is FrameworkElement fe &&
                fe.DataContext is WorkbookNodeViewModel wb)
            {
                e.Handled = true;
                _boundViewModel?.CloseWorkbookCommand.Execute(wb);
            }
        }

        private void OnCloseTabClick(object sender, RoutedEventArgs e)
        {
            e.Handled = true;
            if (_isPreviewMode) return;

            if (sender is FrameworkElement fe && fe.DataContext is WorkbookNodeViewModel wb)
            {
                _boundViewModel?.CloseWorkbookCommand.Execute(wb);
            }
        }

        private void OnNewWorkbookClick(object sender, RoutedEventArgs e)
        {
            if (_isPreviewMode) return;
            _boundViewModel?.CreateNewWorkbookCommand.Execute(null);
        }

        #endregion

        #region Horizontal Scroll

        private void OnTabScrollPreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            if (TabScrollViewer.ScrollableWidth <= 0) return;

            double offset = TabScrollViewer.HorizontalOffset - (e.Delta * 0.6);
            TabScrollViewer.ScrollToHorizontalOffset(Math.Max(0, Math.Min(TabScrollViewer.ScrollableWidth, offset)));
            e.Handled = true;
        }

        private void OnScrollLeftClick(object sender, RoutedEventArgs e)
        {
            TabScrollViewer.ScrollToHorizontalOffset(Math.Max(0, TabScrollViewer.HorizontalOffset - 160));
        }

        private void OnScrollRightClick(object sender, RoutedEventArgs e)
        {
            TabScrollViewer.ScrollToHorizontalOffset(Math.Min(TabScrollViewer.ScrollableWidth, TabScrollViewer.HorizontalOffset + 160));
        }

        private void OnTabScrollChanged(object sender, ScrollChangedEventArgs e) => UpdateScrollButtonsVisibility();
        private void OnTabScrollSizeChanged(object sender, SizeChangedEventArgs e) => UpdateScrollButtonsVisibility();

        private void UpdateScrollButtonsVisibility()
        {
            bool hasOverflow = TabScrollViewer.ScrollableWidth > 1;
            var vis = hasOverflow ? Visibility.Visible : Visibility.Collapsed;
            BtnScrollLeft.Visibility = vis;
            BtnScrollRight.Visibility = vis;
            BtnScrollLeft.IsEnabled = TabScrollViewer.HorizontalOffset > 0.5;
            BtnScrollRight.IsEnabled = TabScrollViewer.HorizontalOffset < TabScrollViewer.ScrollableWidth - 0.5;
        }

        #endregion

        #region Right Menu Handlers

        private void OnMenuButtonClick(object sender, RoutedEventArgs e)
        {
            if (_isPreviewMode) return;

            var settings = WorkbookTabBarSettingsService.Current;
            MnuDockTop.IsChecked = !settings.DockBottom;
            MnuDockBottom.IsChecked = settings.DockBottom;
            MnuHideExtension.IsChecked = settings.HideFileExtension;

            if (BtnTabMenu.ContextMenu != null)
            {
                BtnTabMenu.ContextMenu.PlacementTarget = BtnTabMenu;
                BtnTabMenu.ContextMenu.IsOpen = true;
            }
        }

        private void OnOpenSettingsClick(object sender, RoutedEventArgs e)
        {
            WorkbookTabBarSettingsDialog.ShowDialogWindow(_boundViewModel?.IsDarkTheme ?? false);
        }

        private void OnDockTopClick(object sender, RoutedEventArgs e)
        {
            var s = WorkbookTabBarSettingsService.Current.Clone();
            s.DockBottom = false;
            WorkbookTabBarSettingsService.Save(s);
        }

        private void OnDockBottomClick(object sender, RoutedEventArgs e)
        {
            var s = WorkbookTabBarSettingsService.Current.Clone();
            s.DockBottom = true;
            WorkbookTabBarSettingsService.Save(s);
        }

        private void OnToggleHideExtensionClick(object sender, RoutedEventArgs e)
        {
            var s = WorkbookTabBarSettingsService.Current.Clone();
            s.HideFileExtension = !s.HideFileExtension;
            WorkbookTabBarSettingsService.Save(s);
        }

        private void OnToggleSidePaneClick(object sender, RoutedEventArgs e)
        {
            TaskPaneRegistry.ToggleTaskPaneAuto();
        }

        private void OnRefreshListClick(object sender, RoutedEventArgs e)
        {
            _boundViewModel?.RefreshWorkbooksCommand.Execute(null);
        }

        private void OnCloseOthersClick(object sender, RoutedEventArgs e)
        {
            if (_boundViewModel?.SelectedWorkbook != null)
            {
                _boundViewModel.CloseOtherWorkbooksCommand.Execute(_boundViewModel.SelectedWorkbook);
            }
        }

        private void OnHideTabBarClick(object sender, RoutedEventArgs e)
        {
            WorkbookTabBarRegistry.HideAllPanes();
        }

        #endregion

        /// <summary>
        /// Model nhẹ phục vụ Live Preview trong WorkbookTabBarSettingsDialog.
        /// </summary>
        private sealed class PreviewTabItem
        {
            public string WorkbookName { get; }
            public string TabDisplayName { get; }
            public string FilePath { get; }
            public int SheetCount => 3;
            public bool IsActive { get; }

            public PreviewTabItem(string name, bool isActive, bool hideExtension)
            {
                WorkbookName = name;
                TabDisplayName = hideExtension ? System.IO.Path.GetFileNameWithoutExtension(name) : name;
                FilePath = $@"C:\Reports\2026\{name}";
                IsActive = isActive;
            }
        }
    }
}

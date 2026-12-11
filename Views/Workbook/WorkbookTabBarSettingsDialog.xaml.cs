using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using ExcelSupport.Models;
using ExcelSupport.Services;
using WpfColor = System.Windows.Media.Color;
using WpfColorConverter = System.Windows.Media.ColorConverter;
using WpfMessageBox = System.Windows.MessageBox;

namespace ExcelSupport.Views
{
    public partial class WorkbookTabBarSettingsDialog : Window
    {
        private readonly bool _isDarkTheme;
        private WorkbookTabBarSettings _workingSettings;
        private bool _isInitializing = true;

        public sealed class ShapeOption
        {
            public TabShapeStyle Value { get; set; }
            public string Label { get; set; } = string.Empty;
            public override string ToString() => Label;
        }

        public WorkbookTabBarSettingsDialog(bool isDarkTheme)
        {
            InitializeComponent();
            _isDarkTheme = isDarkTheme;
            _workingSettings = WorkbookTabBarSettingsService.Current.Clone();

            ApplyDialogTheme(isDarkTheme);
            PopulateOptions();
            LoadSettingsToUi(_workingSettings);
            _isInitializing = false;
            RefreshPreview();
        }

        public static void ShowDialogWindow(bool isDarkTheme)
        {
            try
            {
                var dlg = new WorkbookTabBarSettingsDialog(isDarkTheme);
                var hwnd = AddInEvents.Instance?.ExcelAppInstance?.Hwnd ?? 0;
                if (hwnd != 0)
                {
                    new WindowInteropHelper(dlg).Owner = new IntPtr(hwnd);
                }
                System.Windows.Forms.Integration.ElementHost.EnableModelessKeyboardInterop(dlg);
                dlg.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Show WorkbookTabBarSettingsDialog error: {ex.Message}");
            }
        }

        private void ApplyDialogTheme(bool isDark)
        {
            if (isDark)
            {
                Background = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#0F172A"));
                Foreground = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#F8FAFC"));
                Resources["CardBgBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#1E293B"));
                Resources["CardBorderBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#334155"));
                Resources["SubTextBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#94A3B8"));
                Resources["InputBgBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#0F172A"));
                Resources["InputBorderBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#475569"));
                Resources["InputFgBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#F8FAFC"));
            }
            else
            {
                Background = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#F8FAFC"));
                Foreground = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#0F172A"));
                Resources["CardBgBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#FFFFFF"));
                Resources["CardBorderBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#E2E8F0"));
                Resources["SubTextBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#64748B"));
                Resources["InputBgBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#FFFFFF"));
                Resources["InputBorderBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#CBD5E1"));
                Resources["InputFgBrush"] = new SolidColorBrush((WpfColor)WpfColorConverter.ConvertFromString("#0F172A"));
            }
        }

        private void PopulateOptions()
        {
            CboShapeStyle.ItemsSource = new List<ShapeOption>
            {
                new ShapeOption { Value = TabShapeStyle.Trapezoid, Label = LocalizationService.Get("TabBarSettings_ShapeTrapezoid", "Hình thang bo góc (Office Tab)") },
                new ShapeOption { Value = TabShapeStyle.RoundedRectangle, Label = LocalizationService.Get("TabBarSettings_ShapeRoundedRect", "Hình chữ nhật bo góc") },
                new ShapeOption { Value = TabShapeStyle.Rectangle, Label = LocalizationService.Get("TabBarSettings_ShapeRect", "Hình chữ nhật vuông") },
                new ShapeOption { Value = TabShapeStyle.Pill, Label = LocalizationService.Get("TabBarSettings_ShapePill", "Viên thuốc (Pill)") },
                new ShapeOption { Value = TabShapeStyle.Underline, Label = LocalizationService.Get("TabBarSettings_ShapeUnderline", "Phẳng tối giản (Underline)") }
            };

            var fonts = Fonts.SystemFontFamilies
                .Select(f => f.Source)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
                .ToList();
            CboFontFamily.ItemsSource = fonts;
        }

        private void LoadSettingsToUi(WorkbookTabBarSettings s)
        {
            _isInitializing = true;
            try
            {
                CboShapeStyle.SelectedValue = s.ShapeStyle;
                RdoDockTop.IsChecked = !s.DockBottom;
                RdoDockBottom.IsChecked = s.DockBottom;
                ChkHideExtension.IsChecked = s.HideFileExtension;
                ChkShowCloseButton.IsChecked = s.ShowCloseButton;

                RdoWidthFit.IsChecked = s.WidthMode == TabWidthMode.FitToText;
                RdoWidthFixed.IsChecked = s.WidthMode == TabWidthMode.Fixed;
                SldMinWidth.Value = s.MinTabWidth;
                SldMaxWidth.Value = s.MaxTabWidth;
                SldFixedWidth.Value = s.FixedTabWidth;
                SldTabHeight.Value = s.TabHeight;

                CboFontFamily.SelectedItem = (CboFontFamily.ItemsSource as List<string>)?.FirstOrDefault(
                    f => string.Equals(f, s.FontFamily, StringComparison.OrdinalIgnoreCase)) ?? "Segoe UI";
                SldFontSize.Value = s.FontSize;
                ChkActiveBold.IsChecked = s.ActiveTabBold;

                ChkUseCustomColors.IsChecked = s.UseCustomColors;
                TxtFocusColorHex.Text = s.ActiveTabHighlightColorHex ?? string.Empty;
                TxtBarBgHex.Text = s.BarBackgroundHex;
                TxtActiveBgHex.Text = s.ActiveTabBackgroundHex;
                TxtActiveFgHex.Text = s.ActiveTabForegroundHex;
                TxtAccentHex.Text = s.ActiveTabAccentHex;
                TxtInactiveBgHex.Text = s.InactiveTabBackgroundHex;
                TxtInactiveFgHex.Text = s.InactiveTabForegroundHex;

                UpdateSizePanelsVisibility();
                UpdateSliderLabels();
                UpdateColorControlsState();
                UpdateColorSwatches();
            }
            finally
            {
                _isInitializing = false;
            }
        }

        private void SyncUiToWorkingSettings()
        {
            if (CboShapeStyle.SelectedValue is TabShapeStyle shape)
                _workingSettings.ShapeStyle = shape;

            _workingSettings.DockBottom = RdoDockBottom.IsChecked == true;
            _workingSettings.HideFileExtension = ChkHideExtension.IsChecked == true;
            _workingSettings.ShowCloseButton = ChkShowCloseButton.IsChecked == true;

            _workingSettings.WidthMode = RdoWidthFixed.IsChecked == true ? TabWidthMode.Fixed : TabWidthMode.FitToText;
            _workingSettings.MinTabWidth = SldMinWidth.Value;
            _workingSettings.MaxTabWidth = Math.Max(SldMinWidth.Value + 20, SldMaxWidth.Value);
            _workingSettings.FixedTabWidth = SldFixedWidth.Value;
            _workingSettings.TabHeight = SldTabHeight.Value;

            if (CboFontFamily.SelectedItem is string fontName && !string.IsNullOrWhiteSpace(fontName))
                _workingSettings.FontFamily = fontName;
            _workingSettings.FontSize = SldFontSize.Value;
            _workingSettings.ActiveTabBold = ChkActiveBold.IsChecked == true;

            _workingSettings.UseCustomColors = ChkUseCustomColors.IsChecked == true;
            _workingSettings.ActiveTabHighlightColorHex = TxtFocusColorHex.Text.Trim();
            _workingSettings.BarBackgroundHex = TxtBarBgHex.Text.Trim();
            _workingSettings.ActiveTabBackgroundHex = TxtActiveBgHex.Text.Trim();
            _workingSettings.ActiveTabForegroundHex = TxtActiveFgHex.Text.Trim();
            _workingSettings.ActiveTabAccentHex = TxtAccentHex.Text.Trim();
            _workingSettings.InactiveTabBackgroundHex = TxtInactiveBgHex.Text.Trim();
            _workingSettings.InactiveTabForegroundHex = TxtInactiveFgHex.Text.Trim();
        }

        private void RefreshPreview()
        {
            if (_isInitializing) return;
            SyncUiToWorkingSettings();
            PreviewTabBar.SetPreviewMode(_workingSettings, _isDarkTheme);
        }

        private void UpdateSizePanelsVisibility()
        {
            bool isFixed = RdoWidthFixed.IsChecked == true;
            PanelFitSize.Visibility = isFixed ? Visibility.Collapsed : Visibility.Visible;
            PanelFixedSize.Visibility = isFixed ? Visibility.Visible : Visibility.Collapsed;
        }

        private void UpdateSliderLabels()
        {
            TxtMinWidthVal.Text = $"{(int)SldMinWidth.Value} px";
            TxtMaxWidthVal.Text = $"{(int)SldMaxWidth.Value} px";
            TxtFixedWidthVal.Text = $"{(int)SldFixedWidth.Value} px";
            TxtTabHeightVal.Text = $"{(int)SldTabHeight.Value} px";
            TxtFontSizeVal.Text = $"{SldFontSize.Value:0.#} pt";
        }

        private void UpdateColorControlsState()
        {
            bool enabled = ChkUseCustomColors.IsChecked == true;
            PanelCustomColors.IsEnabled = enabled;
            PanelCustomColors.Opacity = enabled ? 1.0 : 0.5;
        }

        private void UpdateColorSwatches()
        {
            SetSwatchColor(BtnPickFocusColor, TxtFocusColorHex.Text);
            SetSwatchColor(BtnPickBarBg, TxtBarBgHex.Text);
            SetSwatchColor(BtnPickActiveBg, TxtActiveBgHex.Text);
            SetSwatchColor(BtnPickActiveFg, TxtActiveFgHex.Text);
            SetSwatchColor(BtnPickAccent, TxtAccentHex.Text);
            SetSwatchColor(BtnPickInactiveBg, TxtInactiveBgHex.Text);
            SetSwatchColor(BtnPickInactiveFg, TxtInactiveFgHex.Text);
        }

        private static void SetSwatchColor(System.Windows.Controls.Button btn, string hex)
        {
            try
            {
                var c = (WpfColor)WpfColorConverter.ConvertFromString(hex.Trim());
                btn.Background = new SolidColorBrush(c);
            }
            catch { }
        }

        #region Event Handlers

        private void OnAnyControlChanged(object sender, RoutedEventArgs e)
        {
            if (_isInitializing) return;
            RefreshPreview();
        }

        private void OnWidthModeChanged(object sender, RoutedEventArgs e)
        {
            if (_isInitializing) return;
            UpdateSizePanelsVisibility();
            RefreshPreview();
        }

        private void OnAnySliderChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
        {
            if (_isInitializing) return;
            if (SldMaxWidth.Value < SldMinWidth.Value + 20)
            {
                SldMaxWidth.Value = Math.Min(SldMaxWidth.Maximum, SldMinWidth.Value + 20);
            }
            UpdateSliderLabels();
            RefreshPreview();
        }

        private void OnCustomColorToggled(object sender, RoutedEventArgs e)
        {
            if (_isInitializing) return;
            UpdateColorControlsState();
            RefreshPreview();
        }

        private void OnFocusColorSwatchClick(object sender, RoutedEventArgs e)
        {
            try
            {
                if (sender is not System.Windows.Controls.Button btn) return;
                string hex = btn.Tag as string ?? string.Empty;

                TxtFocusColorHex.Text = hex;
                if (ChkUseCustomColors.IsChecked == true && !string.IsNullOrEmpty(hex))
                {
                    TxtActiveBgHex.Text = hex;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"OnFocusColorSwatchClick error: {ex.Message}");
            }
        }

        private void OnFocusColorHexChanged(object sender, TextChangedEventArgs e)
        {
            if (_isInitializing) return;
            if (string.IsNullOrWhiteSpace(TxtFocusColorHex.Text))
            {
                BtnPickFocusColor.Background = System.Windows.Media.Brushes.Transparent;
            }
            else
            {
                SetSwatchColor(BtnPickFocusColor, TxtFocusColorHex.Text);
            }
            RefreshPreview();
        }

        private void OnColorHexTextChanged(object sender, TextChangedEventArgs e)
        {
            if (_isInitializing) return;
            UpdateColorSwatches();
            RefreshPreview();
        }

        private void OnPresetClick(object sender, RoutedEventArgs e)
        {
            try
            {
                if (sender is not System.Windows.Controls.Button btn || btn.Tag is not string preset) return;

                _isInitializing = true;
                ChkUseCustomColors.IsChecked = true;

                switch (preset)
                {
                    case "ExcelGreen":
                        TxtBarBgHex.Text = "#F3F4F6";
                        TxtActiveBgHex.Text = "#FFFFFF";
                        TxtActiveFgHex.Text = "#111827";
                        TxtAccentHex.Text = "#217346";
                        TxtInactiveBgHex.Text = "#E5E7EB";
                        TxtInactiveFgHex.Text = "#374151";
                        break;
                    case "OceanBlue":
                        TxtBarBgHex.Text = "#EFF6FF";
                        TxtActiveBgHex.Text = "#FFFFFF";
                        TxtActiveFgHex.Text = "#1E3A8A";
                        TxtAccentHex.Text = "#2563EB";
                        TxtInactiveBgHex.Text = "#DBEAFE";
                        TxtInactiveFgHex.Text = "#3B82F6";
                        break;
                    case "ClassicGray":
                        TxtBarBgHex.Text = "#E2E8F0";
                        TxtActiveBgHex.Text = "#FFFFFF";
                        TxtActiveFgHex.Text = "#0F172A";
                        TxtAccentHex.Text = "#475569";
                        TxtInactiveBgHex.Text = "#CBD5E1";
                        TxtInactiveFgHex.Text = "#334155";
                        break;
                    case "MidnightDark":
                        TxtBarBgHex.Text = "#0F172A";
                        TxtActiveBgHex.Text = "#1E293B";
                        TxtActiveFgHex.Text = "#F8FAFC";
                        TxtAccentHex.Text = "#10B981";
                        TxtInactiveBgHex.Text = "#162032";
                        TxtInactiveFgHex.Text = "#94A3B8";
                        break;
                    case "WarmAmber":
                        TxtBarBgHex.Text = "#FEF3C7";
                        TxtActiveBgHex.Text = "#FFFBEB";
                        TxtActiveFgHex.Text = "#78350F";
                        TxtAccentHex.Text = "#D97706";
                        TxtInactiveBgHex.Text = "#FDE68A";
                        TxtInactiveFgHex.Text = "#92400E";
                        break;
                    case "Violet":
                        TxtBarBgHex.Text = "#F5F3FF";
                        TxtActiveBgHex.Text = "#FFFFFF";
                        TxtActiveFgHex.Text = "#4C1D95";
                        TxtAccentHex.Text = "#7C3AED";
                        TxtInactiveBgHex.Text = "#EDE9FE";
                        TxtInactiveFgHex.Text = "#5B21B6";
                        break;
                }

                _isInitializing = false;
                UpdateColorControlsState();
                UpdateColorSwatches();
                RefreshPreview();
            }
            catch (Exception ex)
            {
                _isInitializing = false;
                System.Diagnostics.Debug.WriteLine($"OnPresetClick error: {ex.Message}");
            }
        }

        private void OnPickColorClick(object sender, RoutedEventArgs e)
        {
            try
            {
                if (sender is not System.Windows.Controls.Button btn || btn.Tag is not string tag) return;

                var targetBox = tag switch
                {
                    "FocusColor" => TxtFocusColorHex,
                    "BarBg" => TxtBarBgHex,
                    "ActiveBg" => TxtActiveBgHex,
                    "ActiveFg" => TxtActiveFgHex,
                    "Accent" => TxtAccentHex,
                    "InactiveBg" => TxtInactiveBgHex,
                    "InactiveFg" => TxtInactiveFgHex,
                    _ => null
                };
                if (targetBox == null) return;

                using var colorDlg = new System.Windows.Forms.ColorDialog { FullOpen = true };
                try
                {
                    var wpfCol = (WpfColor)WpfColorConverter.ConvertFromString(targetBox.Text.Trim());
                    colorDlg.Color = System.Drawing.Color.FromArgb(wpfCol.R, wpfCol.G, wpfCol.B);
                }
                catch { }

                if (colorDlg.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    var c = colorDlg.Color;
                    targetBox.Text = $"#{c.R:X2}{c.G:X2}{c.B:X2}";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"OnPickColorClick error: {ex.Message}");
            }
        }

        private void OnResetClick(object sender, RoutedEventArgs e)
        {
            try
            {
                _workingSettings = WorkbookTabBarSettings.CreateDefault();
                LoadSettingsToUi(_workingSettings);
                RefreshPreview();
            }
            catch (Exception ex)
            {
                WpfMessageBox.Show(this, ex.Message, LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void OnCancelClick(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void OnSaveClick(object sender, RoutedEventArgs e)
        {
            try
            {
                SyncUiToWorkingSettings();
                WorkbookTabBarSettingsService.Save(_workingSettings);
                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                WpfMessageBox.Show(this, ex.Message, LocalizationService.Get("Common_Notice", "Thông Báo"),
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        #endregion
    }
}

using System;
using ExcelDna.Integration;
using ExcelSupport.Host;
using ExcelSupport.Services;
using ExcelSupport.Views;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;

namespace ExcelSupport
{
    /// <summary>
    /// Các macro Excel-DNA và Command phím tắt toàn cục cho Add-in
    /// </summary>
    public static class OracleCommands
    {
        [ExcelCommand(ShortCut = "^+Q", Name = "OracleQuickQueryCommand")]
        public static void OpenOracleQuickQuery()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                OracleQuickQueryDialog.ShowWindow(AddInEvents.MainViewModel?.IsDarkTheme ?? false);
            });
        }
    }

    public static class DesignPageCounterCommands
    {
        [ExcelCommand(ShortCut = "^+H", Name = "ApplyDesignHighlightSelectionCommand")]
        public static void HighlightDesignSelection()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var app = (ExcelApp)ExcelDnaUtil.Application;
                    DesignPageCounterService.HighlightSelection(app);
                }
                catch { }
            });
        }

        [ExcelCommand(ShortCut = "^+%H", Name = "ClearDesignHighlightSelectionCommand")]
        public static void ClearDesignHighlightSelection()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var app = (ExcelApp)ExcelDnaUtil.Application;
                    DesignPageCounterService.ClearHighlightSelection(app);
                }
                catch { }
            });
        }
    }

    public static class TableExportCommands
    {
        [ExcelCommand(ShortCut = "^+M", Name = "ExportMarkdownTableCommand")]
        public static void ExportMarkdownTable()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var app = (ExcelApp)ExcelDnaUtil.Application;
                    TableExportService.QuickCopySelectionToMarkdown(app);
                }
                catch { }
            });
        }
    }

    public static class TaskPaneCommands
    {
        [ExcelCommand(ShortCut = "^+W", Name = "ToggleTaskPaneCommand")]
        public static void ToggleTaskPane()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    TaskPaneRegistry.ToggleTaskPaneAuto();
                }
                catch { }
            });
        }
    }

    public static class AiTranslationCommands
    {
        [ExcelCommand(ShortCut = "{F3}", Name = "OpenAiTranslateDialogCommand")]
        public static void OpenAiTranslateDialog()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    AiTranslateDialog.ShowWindow(AddInEvents.MainViewModel?.IsDarkTheme ?? false);
                }
                catch { }
            });
        }

        [ExcelCommand(ShortCut = "^+T", Name = "AiQuickTranslateCommand")]
        public static void OpenAiQuickTranslatePopup()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    AiQuickTranslatePopup.ShowPopup(AddInEvents.MainViewModel?.IsDarkTheme ?? false);
                }
                catch { }
            });
        }

        [ExcelCommand(ShortCut = "^%T", Name = "AiQuickTranslateAltCommand")]
        public static void OpenAiQuickTranslatePopupAlt()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    AiQuickTranslatePopup.ShowPopup(AddInEvents.MainViewModel?.IsDarkTheme ?? false);
                }
                catch { }
            });
        }
    }

    public static class CommandPaletteCommands
    {
        [ExcelCommand(ShortCut = "^+P", Name = "QuickCommandPaletteCommand")]
        public static void OpenQuickCommandPalette()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    QuickCommandPaletteDialog.ShowWindow(AddInEvents.MainViewModel?.IsDarkTheme ?? false);
                }
                catch { }
            });
        }
    }

    public static class SpecLauncherCommands
    {
        [ExcelCommand(ShortCut = "^+D", Name = "OpenDetailedDesignCommand")]
        public static void OpenDetailedDesign()
        {
            try
            {
                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                var result = ProjectDocumentLauncherService.LaunchFromSelection(app, Models.SpecDocumentType.DetailedDesign);
                if (!result.Success && !string.IsNullOrEmpty(result.Message))
                {
                    System.Windows.MessageBox.Show(result.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
            }
        }

        [ExcelCommand(ShortCut = "^+B", Name = "OpenBasicDesignCommand")]
        public static void OpenBasicDesign()
        {
            try
            {
                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                var result = ProjectDocumentLauncherService.LaunchFromSelection(app, Models.SpecDocumentType.BasicDesign);
                if (!result.Success && !string.IsNullOrEmpty(result.Message))
                {
                    System.Windows.MessageBox.Show(result.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
            }
        }

        [ExcelCommand(ShortCut = "^+J", Name = "OpenTestSpecCommand")]
        public static void OpenTestSpec()
        {
            try
            {
                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                var result = ProjectDocumentLauncherService.LaunchFromSelection(app, Models.SpecDocumentType.TestSpec);
                if (!result.Success && !string.IsNullOrEmpty(result.Message))
                {
                    System.Windows.MessageBox.Show(result.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
            }
        }

        [ExcelCommand(ShortCut = "^+R", Name = "SearchRedmineQaCommand")]
        public static void SearchRedmineQa()
        {
            try
            {
                var profile = ProjectProfileManager.GetActiveProfile();
                if (profile == null)
                {
                    System.Windows.MessageBox.Show(
                        LocalizationService.Get("SpecLauncher_NoProfileMsg"),
                        LocalizationService.Get("Common_Notice", "Thông Báo"),
                        System.Windows.MessageBoxButton.OK,
                        System.Windows.MessageBoxImage.Warning);
                    return;
                }

                if (!profile.RedmineConnection.IsConfigured)
                {
                    System.Windows.MessageBox.Show(
                        LocalizationService.Get("Redmine_MsgNotConfiguredProfile", profile.Name),
                        LocalizationService.Get("Common_Notice", "Thông Báo"),
                        System.Windows.MessageBoxButton.OK,
                        System.Windows.MessageBoxImage.Warning);
                    return;
                }

                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                string keyword = RedmineService.ExtractActiveCellKeyword(app);
                if (string.IsNullOrWhiteSpace(keyword))
                {
                    System.Windows.MessageBox.Show(
                        LocalizationService.Get("Redmine_MsgEmptySelection"),
                        LocalizationService.Get("Common_Notice", "Thông Báo"),
                        System.Windows.MessageBoxButton.OK,
                        System.Windows.MessageBoxImage.Warning);
                    return;
                }

                RedmineQaSummaryDialog.ShowWindow(
                    profile,
                    keyword,
                    AddInEvents.MainViewModel?.IsDarkTheme ?? false);
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
            }
        }

        [ExcelCommand(ShortCut = "^+K", Name = "SqlScriptGeneratorCommand")]
        public static void OpenSqlScriptGenerator()
        {
            try
            {
                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                Views.SqlScriptGeneratorDialog.ShowWindow(app, AddInEvents.MainViewModel?.IsDarkTheme ?? false);
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
            }
        }

        [ExcelCommand(Name = "OracleSpecToPlSqlGeneratorCommand")]
        public static void OpenOracleSpecToPlSqlGenerator()
        {
            try
            {
                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                Views.OracleSpecToPlSqlDialog.ShowWindow(app, AddInEvents.MainViewModel?.IsDarkTheme ?? false);
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message, "Thông Báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Warning);
            }
        }
    }

    public static class SettingsCommands
    {
        [ExcelCommand(ShortCut = "^+I", Name = "OpenSettingsCommand")]
        public static void OpenSettings()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    RibbonCustomizeDialog.ShowWindow(0, null);
                }
                catch { }
            });
        }
    }
}

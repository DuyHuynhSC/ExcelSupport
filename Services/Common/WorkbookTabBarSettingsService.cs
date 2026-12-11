using System;
using ExcelSupport.Helpers;
using ExcelSupport.Models;

namespace ExcelSupport.Services
{
    /// <summary>
    /// Quản lý lưu/đọc và phát sự kiện thay đổi cấu hình thanh Tab ngang Workbook.
    /// </summary>
    public static class WorkbookTabBarSettingsService
    {
        private const string ConfigFileName = "workbook_tab_bar_settings.json";
        private static readonly object _lock = new object();
        private static WorkbookTabBarSettings? _current;

        public static event Action<WorkbookTabBarSettings>? SettingsChanged;

        public static WorkbookTabBarSettings Current
        {
            get
            {
                lock (_lock)
                {
                    if (_current == null)
                    {
                        _current = JsonConfigStore.Load(ConfigFileName, WorkbookTabBarSettings.CreateDefault);
                    }
                    return _current;
                }
            }
        }

        public static void Save(WorkbookTabBarSettings settings)
        {
            if (settings == null) return;

            var sanitized = Sanitize(settings.Clone());
            lock (_lock)
            {
                _current = sanitized;
                JsonConfigStore.Save(ConfigFileName, sanitized);
            }

            SettingsChanged?.Invoke(sanitized);
        }

        public static void ResetToDefault()
        {
            Save(WorkbookTabBarSettings.CreateDefault());
        }

        private static WorkbookTabBarSettings Sanitize(WorkbookTabBarSettings s)
        {
            s.MinTabWidth = Clamp(s.MinTabWidth, 60, 200);
            s.MaxTabWidth = Clamp(s.MaxTabWidth, Math.Max(s.MinTabWidth, 100), 360);
            s.FixedTabWidth = Clamp(s.FixedTabWidth, 80, 320);
            s.TabHeight = Clamp(s.TabHeight, 26, 44);
            s.FontSize = Clamp(s.FontSize, 9, 16);
            if (string.IsNullOrWhiteSpace(s.FontFamily))
            {
                s.FontFamily = "Segoe UI";
            }
            return s;
        }

        private static double Clamp(double value, double min, double max)
        {
            if (double.IsNaN(value) || double.IsInfinity(value)) return min;
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }
    }
}

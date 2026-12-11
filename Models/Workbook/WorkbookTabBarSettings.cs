using System;

namespace ExcelSupport.Models
{
    public enum TabShapeStyle
    {
        Trapezoid,
        RoundedRectangle,
        Rectangle,
        Pill,
        Underline
    }

    public enum TabWidthMode
    {
        FitToText,
        Fixed
    }

    /// <summary>
    /// Cấu hình giao diện và hành vi cho thanh Tab ngang quản lý Workbook.
    /// </summary>
    public class WorkbookTabBarSettings
    {
        public TabShapeStyle ShapeStyle { get; set; } = TabShapeStyle.Trapezoid;
        public TabWidthMode WidthMode { get; set; } = TabWidthMode.FitToText;

        public double MinTabWidth { get; set; } = 90;
        public double MaxTabWidth { get; set; } = 190;
        public double FixedTabWidth { get; set; } = 145;
        public double TabHeight { get; set; } = 32;

        public string FontFamily { get; set; } = "Segoe UI";
        public double FontSize { get; set; } = 12;
        public bool ActiveTabBold { get; set; } = true;

        public bool DockBottom { get; set; } = false;
        public bool HideFileExtension { get; set; } = false;
        public bool ShowCloseButton { get; set; } = true;

        public bool UseCustomColors { get; set; } = false;
        public string ColorPresetName { get; set; } = "Auto";
        public string ActiveTabHighlightColorHex { get; set; } = "#A7D7B8";

        public string BarBackgroundHex { get; set; } = "#F3F4F6";
        public string ActiveTabBackgroundHex { get; set; } = "#FFFFFF";
        public string ActiveTabForegroundHex { get; set; } = "#111827";
        public string ActiveTabAccentHex { get; set; } = "#217346";
        public string InactiveTabBackgroundHex { get; set; } = "#E5E7EB";
        public string InactiveTabForegroundHex { get; set; } = "#374151";

        public static WorkbookTabBarSettings CreateDefault() => new WorkbookTabBarSettings();

        public WorkbookTabBarSettings Clone() => (WorkbookTabBarSettings)MemberwiseClone();
    }
}

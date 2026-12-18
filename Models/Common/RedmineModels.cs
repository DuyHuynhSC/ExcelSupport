using System;
using System.Collections.Generic;
using System.Globalization;

namespace ExcelSupport.Models
{
    /// <summary>
    /// Cấu hình kết nối Redmine theo từng Project Profile
    /// </summary>
    public class RedmineConnectionConfig : ObservableModel
    {
        private string _baseUrl = string.Empty;
        private string _projectIdentifier = string.Empty;
        private string _apiKey = string.Empty;
        private string _qaTrackerName = "Q&A";
        private int _moduleCustomFieldId = 2;

        public string BaseUrl
        {
            get => _baseUrl;
            set { _baseUrl = value; OnPropertyChanged(nameof(BaseUrl)); }
        }

        public string ProjectIdentifier
        {
            get => _projectIdentifier;
            set { _projectIdentifier = value; OnPropertyChanged(nameof(ProjectIdentifier)); }
        }

        public string ApiKey
        {
            get => _apiKey;
            set { _apiKey = value; OnPropertyChanged(nameof(ApiKey)); }
        }

        public string QaTrackerName
        {
            get => _qaTrackerName;
            set { _qaTrackerName = value; OnPropertyChanged(nameof(QaTrackerName)); }
        }

        public int ModuleCustomFieldId
        {
            get => _moduleCustomFieldId;
            set { _moduleCustomFieldId = value; OnPropertyChanged(nameof(ModuleCustomFieldId)); }
        }

        [Newtonsoft.Json.JsonIgnore]
        public bool IsConfigured =>
            !string.IsNullOrWhiteSpace(BaseUrl) &&
            !string.IsNullOrWhiteSpace(ProjectIdentifier) &&
            !string.IsNullOrWhiteSpace(ApiKey);

        public RedmineConnectionConfig Clone()
        {
            return new RedmineConnectionConfig
            {
                BaseUrl = BaseUrl,
                ProjectIdentifier = ProjectIdentifier,
                ApiKey = ApiKey,
                QaTrackerName = QaTrackerName,
                ModuleCustomFieldId = ModuleCustomFieldId
            };
        }
    }

    /// <summary>
    /// Thông tin một ticket/issue Redmine (Bug / Q&A / Task...)
    /// </summary>
    public class RedmineIssueItem
    {
        public int Id { get; set; }
        public string TrackerName { get; set; } = string.Empty;
        public string StatusName { get; set; } = string.Empty;
        public bool IsClosed { get; set; }
        public string PriorityName { get; set; } = string.Empty;
        public string VersionName { get; set; } = string.Empty;
        public string CategoryName { get; set; } = string.Empty;
        public int DoneRatio { get; set; }
        public string Subject { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string ModuleValue { get; set; } = string.Empty;
        public string PhaseFindBugRaw { get; set; } = string.Empty;
        public string PhaseFindBug { get; set; } = string.Empty;
        public string BugCf27Raw { get; set; } = string.Empty;
        public string BugWeightRaw { get; set; } = string.Empty;
        public double? BugWeight { get; set; }
        public List<string> SplitModules { get; set; } = new List<string>();
        public bool IsMultiModule { get; set; }
        public bool IsSplitClone { get; set; }
        public double EffectiveBugWeight => IsSplitClone ? 1d : (IsMultiModule ? 0d : (BugWeight ?? 0d));
        public string BugWeightDisplay => IsSplitClone
            ? "1"
            : (IsMultiModule
                ? "0"
                : (BugWeight.HasValue ? BugWeight.Value.ToString("0.##", CultureInfo.InvariantCulture) : string.Empty));
        public string QaNo { get; set; } = string.Empty;
        public string AssigneeName { get; set; } = string.Empty;
        public string AuthorName { get; set; } = string.Empty;
        public DateTime? CreatedOn { get; set; }
        public DateTime? DueDate { get; set; }
        public DateTime? UpdatedOn { get; set; }
        public string IssueUrl { get; set; } = string.Empty;

        public string UpdatedOnDisplay => UpdatedOn?.ToString("yyyy-MM-dd HH:mm") ?? string.Empty;
        public string CreatedOnDisplay => CreatedOn?.ToString("yyyy-MM-dd HH:mm") ?? string.Empty;
        public string DueDateDisplay => DueDate?.ToString("yyyy-MM-dd") ?? string.Empty;

        public RedmineIssueItem CloneForSplitModule(string singleModule)
        {
            return new RedmineIssueItem
            {
                Id = Id,
                TrackerName = TrackerName,
                StatusName = StatusName,
                IsClosed = IsClosed,
                PriorityName = PriorityName,
                VersionName = VersionName,
                CategoryName = CategoryName,
                DoneRatio = DoneRatio,
                Subject = Subject,
                Description = Description,
                ModuleValue = singleModule,
                SplitModules = new List<string> { singleModule },
                IsMultiModule = false,
                IsSplitClone = true,
                PhaseFindBugRaw = PhaseFindBugRaw,
                PhaseFindBug = PhaseFindBug,
                BugCf27Raw = BugCf27Raw,
                BugWeightRaw = "1",
                BugWeight = 1d,
                QaNo = QaNo,
                AssigneeName = AssigneeName,
                AuthorName = AuthorName,
                CreatedOn = CreatedOn,
                DueDate = DueDate,
                UpdatedOn = UpdatedOn,
                IssueUrl = IssueUrl
            };
        }
    }

    public class RedmineLookupItem
    {
        public int Id { get; set; }
        public string Name { get; set; } = string.Empty;

        public override string ToString() => Name;
    }

    public class RedmineProjectMetadata
    {
        public string ProjectName { get; set; } = string.Empty;
        public List<RedmineLookupItem> Trackers { get; set; } = new List<RedmineLookupItem>();
        public List<RedmineLookupItem> Versions { get; set; } = new List<RedmineLookupItem>();
        public List<RedmineLookupItem> Assignees { get; set; } = new List<RedmineLookupItem>();
        public bool Loaded { get; set; }
    }

    public enum RedmineStatusFilter
    {
        Open = 0,
        Closed = 1,
        All = 2
    }

    public class RedmineIssueQuery
    {
        public int? TrackerId { get; set; }
        public string TrackerName { get; set; } = string.Empty;
        public RedmineStatusFilter StatusFilter { get; set; } = RedmineStatusFilter.Open;
        public int? VersionId { get; set; }
        public int? AssigneeId { get; set; }
        public DateTime? UpdatedSince { get; set; }
        public string PhaseFindBugValue { get; set; } = string.Empty;
        public List<string> ModuleKeywords { get; set; } = new List<string>();
    }

    public class RedmineExcelExportOptions
    {
        public bool IncludeDescription { get; set; } = false;
        public bool HighlightChanges { get; set; } = true;
        public bool IncludeInternalNoteColumns { get; set; } = true;
        public string SuggestedSheetName { get; set; } = string.Empty;
        public string TrackerLabel { get; set; } = string.Empty;
    }

    public class RedmineUpsertResult
    {
        public bool Success { get; set; }
        public string ErrorMessage { get; set; } = string.Empty;
        public string TargetSheetName { get; set; } = string.Empty;
        public int UpdatedRows { get; set; }
        public int InsertedRows { get; set; }
        public int UnchangedRows { get; set; }
        public int UpdatedCells { get; set; }
        public int TotalRowsWritten { get; set; }
    }

    /// <summary>
    /// Kết quả tra cứu Q&A trên Redmine theo Module
    /// </summary>
    public class RedmineQaSearchResult
    {
        public bool Success { get; set; }
        public string ErrorMessage { get; set; } = string.Empty;
        public string Keyword { get; set; } = string.Empty;
        public string ProjectName { get; set; } = string.Empty;
        public string RedmineFilterUrl { get; set; } = string.Empty;
        public int? ResolvedTrackerId { get; set; }

        public int ConfirmedCount { get; set; }
        public int FeedbackCount { get; set; }
        public int ResolvedCount { get; set; }
        public int OtherOpenCount { get; set; }
        public int TotalOpenQaCount { get; set; }

        public List<RedmineIssueItem> Issues { get; set; } = new List<RedmineIssueItem>();
    }

    /// <summary>
    /// Thống kê Q&A cho từng Module khi quét nhiều ô
    /// </summary>
    public class RedmineModuleSummaryItem
    {
        public string ModuleKeyword { get; set; } = string.Empty;
        public int ConfirmedCount { get; set; }
        public int FeedbackCount { get; set; }
        public int ResolvedCount { get; set; }
        public int OtherOpenCount { get; set; }
        public int TotalOpenQaCount { get; set; }
        public double TotalBugWeight { get; set; }
        public bool HasMultiModuleBonus { get; set; }
        public string TotalBugWeightDisplay => TotalBugWeight.ToString("0.##", CultureInfo.InvariantCulture);
        public string RedmineFilterUrl { get; set; } = string.Empty;
        public List<RedmineIssueItem> Issues { get; set; } = new List<RedmineIssueItem>();
    }

    /// <summary>
    /// Kết quả tra cứu Q&A trên Redmine cho 1 hoặc nhiều Module
    /// </summary>
    public class RedmineMultiModuleSearchResult
    {
        public bool Success { get; set; }
        public string ErrorMessage { get; set; } = string.Empty;
        public string ProjectName { get; set; } = string.Empty;
        public int? ResolvedTrackerId { get; set; }
        public List<string> Keywords { get; set; } = new List<string>();
        public List<RedmineModuleSummaryItem> ModuleSummaries { get; set; } = new List<RedmineModuleSummaryItem>();
        public List<RedmineIssueItem> AllIssues { get; set; } = new List<RedmineIssueItem>();

        public int TotalConfirmedCount { get; set; }
        public int TotalFeedbackCount { get; set; }
        public int TotalResolvedCount { get; set; }
        public int TotalOtherOpenCount { get; set; }
        public int TotalOpenQaCount { get; set; }
        public double TotalBugWeight { get; set; }
        public bool HasMultiModuleBonus { get; set; }
        public string TotalBugWeightDisplay => TotalBugWeight.ToString("0.##", CultureInfo.InvariantCulture);
        public string PrimaryRedmineFilterUrl { get; set; } = string.Empty;
    }
}

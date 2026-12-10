using System;
using System.Collections.Generic;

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
    /// Thông tin một ticket/issue Redmine (Q&A)
    /// </summary>
    public class RedmineIssueItem
    {
        public int Id { get; set; }
        public string TrackerName { get; set; } = string.Empty;
        public string StatusName { get; set; } = string.Empty;
        public bool IsClosed { get; set; }
        public string Subject { get; set; } = string.Empty;
        public string ModuleValue { get; set; } = string.Empty;
        public string QaNo { get; set; } = string.Empty;
        public string AssigneeName { get; set; } = string.Empty;
        public string AuthorName { get; set; } = string.Empty;
        public DateTime? UpdatedOn { get; set; }
        public string IssueUrl { get; set; } = string.Empty;

        public string UpdatedOnDisplay => UpdatedOn?.ToString("yyyy-MM-dd HH:mm") ?? string.Empty;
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
        public string PrimaryRedmineFilterUrl { get; set; } = string.Empty;
    }
}

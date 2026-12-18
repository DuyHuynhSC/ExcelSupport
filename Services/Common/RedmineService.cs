using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using ExcelSupport.Helpers;
using ExcelSupport.Models;
using Newtonsoft.Json.Linq;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;

namespace ExcelSupport.Services
{
    /// <summary>
    /// Service kết nối Redmine REST API để kiểm tra kết nối và tra cứu Q&A theo Module
    /// </summary>
    public static class RedmineService
    {
        private static readonly HttpClient HttpClientInstance;
        private static readonly ConcurrentDictionary<string, int> TrackerIdCache =
            new ConcurrentDictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private static readonly ConcurrentDictionary<string, RedmineProjectMetadata> ProjectMetadataCache =
            new ConcurrentDictionary<string, RedmineProjectMetadata>(StringComparer.OrdinalIgnoreCase);

        public const int PhaseFindBugCustomFieldId = 14;
        public const int BugFilterCustomFieldId = 27;
        public const string BugFilterCustomFieldValue = "0";
        public const int BugWeightCustomFieldId = 9;

        private static readonly Dictionary<string, string> PhaseFindBugMap =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "8", "Review Detail Design" },
                { "11", "UT" },
                { "17", "Testing Before Delivery" },
                { "29", "Testing of Customer" }
            };

        public static string ResolvePhaseFindBugLabel(string? rawValue)
        {
            if (string.IsNullOrWhiteSpace(rawValue)) return string.Empty;
            string trimmed = rawValue!.Trim();
            return PhaseFindBugMap.TryGetValue(trimmed, out string? label) ? label : trimmed;
        }

        private static readonly Regex ProjectUrlRegex = new Regex(
            @"^(https?://[^/]+)/projects/([^/?#]+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        static RedmineService()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            HttpClientInstance = new HttpClient
            {
                Timeout = TimeSpan.FromSeconds(30)
            };
        }

        /// <summary>
        /// Chuẩn hóa URL người dùng nhập; nếu là URL project đầy đủ thì tách BaseUrl và ProjectIdentifier.
        /// </summary>
        public static bool TryParseRedmineProjectUrl(
            string? rawUrl,
            out string normalizedBaseUrl,
            out string extractedProjectSlug)
        {
            normalizedBaseUrl = string.Empty;
            extractedProjectSlug = string.Empty;

            if (string.IsNullOrWhiteSpace(rawUrl))
            {
                return false;
            }

            string trimmed = rawUrl!.Trim().TrimEnd('/');
            var match = ProjectUrlRegex.Match(trimmed);
            if (match.Success)
            {
                normalizedBaseUrl = match.Groups[1].Value.TrimEnd('/');
                extractedProjectSlug = Uri.UnescapeDataString(match.Groups[2].Value);
                return true;
            }

            if (Uri.TryCreate(trimmed, UriKind.Absolute, out var uri) &&
                (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps))
            {
                normalizedBaseUrl = $"{uri.Scheme}://{uri.Authority}".TrimEnd('/');
                return false;
            }

            normalizedBaseUrl = trimmed;
            return false;
        }

        /// <summary>
        /// Trích xuất giá trị từ ô đang chọn trên Excel (ActiveCell ưu tiên, fallback Selection).
        /// </summary>
        public static string ExtractActiveCellKeyword(ExcelApp? app)
        {
            if (app == null) return string.Empty;

            try
            {
                var activeCell = app.ActiveCell;
                if (activeCell != null)
                {
                    bool isHidden = false;
                    try
                    {
                        isHidden = Convert.ToBoolean(activeCell.EntireRow.Hidden) ||
                                   Convert.ToBoolean(activeCell.EntireColumn.Hidden);
                    }
                    catch { }

                    if (!isHidden)
                    {
                        object? val = null;
                        try { val = activeCell.Value2; } catch { }
                        if (val == null)
                        {
                            try { val = activeCell.Value; } catch { }
                        }

                        string raw = val?.ToString()?.Trim() ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(raw))
                        {
                            var lines = raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                            if (lines.Length > 0)
                            {
                                return lines[0].Trim();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineService.ExtractActiveCellKeyword] ActiveCell error: {ex.Message}");
            }

            var keywords = ProjectDocumentLauncherService.ExtractKeywordsFromSelection(app);
            return keywords.FirstOrDefault() ?? string.Empty;
        }

        /// <summary>
        /// Trích xuất danh sách các mã Module từ vùng ô đang chọn trên Excel,
        /// CHỈ lấy các ô đang hiển thị (visible / đang được lọc filter), bỏ qua dòng/cột bị ẩn.
        /// </summary>
        public static List<string> ExtractSelectionKeywords(ExcelApp? app, int maxCount = 50)
        {
            var keywords = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (app == null || maxCount <= 0) return keywords;

            void AddCellText(object? val)
            {
                if (val == null || keywords.Count >= maxCount) return;
                string raw = val.ToString()?.Trim() ?? string.Empty;
                if (string.IsNullOrWhiteSpace(raw)) return;

                var lines = raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (var line in lines)
                {
                    if (keywords.Count >= maxCount) break;
                    string trimmed = line.Trim();
                    if (!string.IsNullOrWhiteSpace(trimmed) && seen.Add(trimmed))
                    {
                        keywords.Add(trimmed);
                    }
                }
            }

            try
            {
                if (app.Selection is not ExcelRange)
                {
                    string single = ExtractActiveCellKeyword(app);
                    if (!string.IsNullOrWhiteSpace(single)) keywords.Add(single);
                    return keywords;
                }

                var visibleRows = ClipboardBridge.ExtractVisibleSelectionValues(app);
                foreach (var row in visibleRows)
                {
                    if (keywords.Count >= maxCount) break;
                    foreach (var cellVal in row)
                    {
                        if (keywords.Count >= maxCount) break;
                        AddCellText(cellVal);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineService.ExtractSelectionKeywords] Error: {ex.Message}");
            }

            return keywords;
        }

        /// <summary>
        /// Tách danh sách Module từ chuỗi người dùng nhập trên thanh tìm kiếm (phân tách bằng ',', ';', xuống dòng).
        /// </summary>
        public static List<string> ParseKeywordsInput(string? rawInput, int maxCount = 50)
        {
            var list = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (string.IsNullOrWhiteSpace(rawInput) || maxCount <= 0) return list;

            var parts = rawInput!.Split(new[] { ',', ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var part in parts)
            {
                if (list.Count >= maxCount) break;
                string trimmed = part.Trim();
                if (!string.IsNullOrWhiteSpace(trimmed) && seen.Add(trimmed))
                {
                    list.Add(trimmed);
                }
            }

            return list;
        }

        /// <summary>
        /// Kiểm tra kết nối Redmine, API Key, Project và Tracker Q&A.
        /// </summary>
        public static async Task<(bool Success, string Message, string ProjectName, int? TrackerId)> TestConnectionAsync(
            RedmineConnectionConfig config)
        {
            if (config == null || !config.IsConfigured)
            {
                return (false, LocalizationService.Get("Redmine_MsgMissingConfig"), string.Empty, null);
            }

            TryParseRedmineProjectUrl(config.BaseUrl, out string baseUrl, out string extractedSlug);
            string projectId = string.IsNullOrWhiteSpace(config.ProjectIdentifier)
                ? extractedSlug
                : config.ProjectIdentifier.Trim();
            string trackerName = string.IsNullOrWhiteSpace(config.QaTrackerName)
                ? "Q&A"
                : config.QaTrackerName.Trim();

            try
            {
                string url = $"{baseUrl}/projects/{Uri.EscapeDataString(projectId)}.json?include=trackers";
                var (ok, statusCode, body, err) = await SendGetAsync(url, config.ApiKey.Trim()).ConfigureAwait(false);
                if (!ok)
                {
                    return (false, FormatHttpError(statusCode, err), string.Empty, null);
                }

                var root = JObject.Parse(body);
                var projectObj = root["project"] as JObject;
                if (projectObj == null)
                {
                    return (false, LocalizationService.Get("Redmine_MsgInvalidResponse"), string.Empty, null);
                }

                string projectName = projectObj["name"]?.ToString() ?? projectId;
                int? trackerId = FindTrackerIdFromArray(projectObj["trackers"] as JArray, trackerName);

                if (trackerId == null)
                {
                    trackerId = await FetchTrackerIdFromGlobalAsync(baseUrl, config.ApiKey.Trim(), trackerName).ConfigureAwait(false);
                }

                if (trackerId.HasValue)
                {
                    CacheTrackerId(baseUrl, projectId, trackerName, trackerId.Value);
                    string msg = LocalizationService.Get("Redmine_MsgTestSuccessWithTracker", projectName, trackerName, trackerId.Value);
                    return (true, msg, projectName, trackerId);
                }
                else
                {
                    string msg = LocalizationService.Get("Redmine_MsgTestSuccessNoTracker", projectName, trackerName);
                    return (true, msg, projectName, null);
                }
            }
            catch (Exception ex)
            {
                return (false, ex.Message, string.Empty, null);
            }
        }

        /// <summary>
        /// Phân giải tracker_id theo tên Tracker (VD: "Q&A"), có cache trong bộ nhớ.
        /// </summary>
        public static async Task<int?> ResolveTrackerIdAsync(RedmineConnectionConfig config)
        {
            if (config == null || !config.IsConfigured) return null;

            TryParseRedmineProjectUrl(config.BaseUrl, out string baseUrl, out string extractedSlug);
            string projectId = string.IsNullOrWhiteSpace(config.ProjectIdentifier)
                ? extractedSlug
                : config.ProjectIdentifier.Trim();
            string trackerName = string.IsNullOrWhiteSpace(config.QaTrackerName)
                ? "Q&A"
                : config.QaTrackerName.Trim();

            string cacheKey = BuildTrackerCacheKey(baseUrl, projectId, trackerName);
            if (TrackerIdCache.TryGetValue(cacheKey, out int cachedId))
            {
                return cachedId;
            }

            try
            {
                string projUrl = $"{baseUrl}/projects/{Uri.EscapeDataString(projectId)}.json?include=trackers";
                var (ok, _, body, _) = await SendGetAsync(projUrl, config.ApiKey.Trim()).ConfigureAwait(false);
                if (ok)
                {
                    var root = JObject.Parse(body);
                    int? found = FindTrackerIdFromArray(root["project"]?["trackers"] as JArray, trackerName);
                    if (found.HasValue)
                    {
                        TrackerIdCache[cacheKey] = found.Value;
                        return found;
                    }
                }

                int? globalFound = await FetchTrackerIdFromGlobalAsync(baseUrl, config.ApiKey.Trim(), trackerName).ConfigureAwait(false);
                if (globalFound.HasValue)
                {
                    TrackerIdCache[cacheKey] = globalFound.Value;
                    return globalFound;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineService.ResolveTrackerIdAsync] Error: {ex.Message}");
            }

            return null;
        }

        /// <summary>
        /// Tìm kiếm Q&A trên Redmine theo Tracker Name (VD: "Q&A") và Custom Field Module (contains keyword).
        /// </summary>
        public static async Task<RedmineQaSearchResult> SearchQaByModuleAsync(
            RedmineConnectionConfig config,
            string moduleKeyword)
        {
            var result = new RedmineQaSearchResult
            {
                Keyword = moduleKeyword?.Trim() ?? string.Empty
            };

            if (config == null || !config.IsConfigured)
            {
                result.Success = false;
                result.ErrorMessage = LocalizationService.Get("Redmine_MsgMissingConfig");
                return result;
            }

            if (string.IsNullOrWhiteSpace(result.Keyword))
            {
                result.Success = false;
                result.ErrorMessage = LocalizationService.Get("Redmine_MsgEmptyKeyword");
                return result;
            }

            TryParseRedmineProjectUrl(config.BaseUrl, out string baseUrl, out string extractedSlug);
            string projectId = string.IsNullOrWhiteSpace(config.ProjectIdentifier)
                ? extractedSlug
                : config.ProjectIdentifier.Trim();
            string apiKey = config.ApiKey.Trim();
            string trackerName = string.IsNullOrWhiteSpace(config.QaTrackerName)
                ? "Q&A"
                : config.QaTrackerName.Trim();
            int moduleCfId = config.ModuleCustomFieldId > 0 ? config.ModuleCustomFieldId : 2;

            try
            {
                int? trackerId = await ResolveTrackerIdAsync(config).ConfigureAwait(false);
                result.ResolvedTrackerId = trackerId;
                result.RedmineFilterUrl = BuildWebFilterUrl(baseUrl, projectId, trackerId, moduleCfId, result.Keyword);

                var rawIssues = new List<JObject>();
                const int pageSize = 100;
                const int maxPages = 10;
                int offset = 0;

                for (int page = 0; page < maxPages; page++)
                {
                    string queryUrl = BuildIssuesApiUrl(baseUrl, projectId, trackerId, moduleCfId, result.Keyword, pageSize, offset);
                    var (ok, statusCode, body, err) = await SendGetAsync(queryUrl, apiKey).ConfigureAwait(false);

                    if (!ok)
                    {
                        result.Success = false;
                        result.ErrorMessage = FormatHttpError(statusCode, err);
                        return result;
                    }

                    var root = JObject.Parse(body);
                    var issuesArr = root["issues"] as JArray;
                    if (issuesArr == null || issuesArr.Count == 0)
                    {
                        break;
                    }

                    foreach (var token in issuesArr)
                    {
                        if (token is JObject issueObj)
                        {
                            rawIssues.Add(issueObj);
                        }
                    }

                    int totalCount = root["total_count"]?.Value<int>() ?? rawIssues.Count;
                    offset += issuesArr.Count;
                    if (offset >= totalCount)
                    {
                        break;
                    }
                }

                // Lọc kiểm chứng lại ở client theo Tracker Name và Custom Field Module (contains)
                var filtered = new List<RedmineIssueItem>();
                foreach (var issueObj in rawIssues)
                {
                    if (!TryParseIssueItem(issueObj, baseUrl, trackerName, moduleCfId, out var item, out string issueProjectName))
                    {
                        continue;
                    }

                    if (item.ModuleValue.IndexOf(result.Keyword, StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        continue;
                    }

                    if (string.IsNullOrEmpty(result.ProjectName) && !string.IsNullOrEmpty(issueProjectName))
                    {
                        result.ProjectName = issueProjectName;
                    }

                    filtered.Add(item);
                    IncrementStatusCount(item.StatusName, ref result);
                }

                if (string.IsNullOrEmpty(result.ProjectName))
                {
                    result.ProjectName = projectId;
                }

                result.Issues = filtered;
                result.TotalOpenQaCount = filtered.Count;
                result.Success = true;
                return result;
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.ErrorMessage = ex.Message;
                return result;
            }
        }

        /// <summary>
        /// Tìm kiếm Q&A trên Redmine cho 1 hoặc nhiều Module cùng lúc.
        /// Tối ưu gọi 1 lần theo Tracker Name (khi total_count <= 1000) và gom nhóm theo từng Module.
        /// </summary>
        public static async Task<RedmineMultiModuleSearchResult> SearchQaByModulesAsync(
            RedmineConnectionConfig config,
            IEnumerable<string> moduleKeywords)
        {
            var keywordList = new List<string>();
            var seenKw = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (moduleKeywords != null)
            {
                foreach (var kw in moduleKeywords)
                {
                    string trimmed = kw?.Trim() ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(trimmed) && seenKw.Add(trimmed))
                    {
                        keywordList.Add(trimmed);
                    }
                }
            }

            var multiResult = new RedmineMultiModuleSearchResult
            {
                Keywords = keywordList
            };

            if (config == null || !config.IsConfigured)
            {
                multiResult.Success = false;
                multiResult.ErrorMessage = LocalizationService.Get("Redmine_MsgMissingConfig");
                return multiResult;
            }

            if (keywordList.Count == 0)
            {
                multiResult.Success = false;
                multiResult.ErrorMessage = LocalizationService.Get("Redmine_MsgEmptyKeyword");
                return multiResult;
            }

            // Trường hợp 1 Module: gọi hàm đơn lẻ để tối ưu filter trực tiếp trên server
            if (keywordList.Count == 1)
            {
                var single = await SearchQaByModuleAsync(config, keywordList[0]).ConfigureAwait(false);
                multiResult.Success = single.Success;
                multiResult.ErrorMessage = single.ErrorMessage;
                multiResult.ProjectName = single.ProjectName;
                multiResult.ResolvedTrackerId = single.ResolvedTrackerId;
                multiResult.PrimaryRedmineFilterUrl = single.RedmineFilterUrl;

                if (single.Success)
                {
                    multiResult.ModuleSummaries.Add(new RedmineModuleSummaryItem
                    {
                        ModuleKeyword = single.Keyword,
                        ConfirmedCount = single.ConfirmedCount,
                        FeedbackCount = single.FeedbackCount,
                        ResolvedCount = single.ResolvedCount,
                        OtherOpenCount = single.OtherOpenCount,
                        TotalOpenQaCount = single.TotalOpenQaCount,
                        RedmineFilterUrl = single.RedmineFilterUrl,
                        Issues = single.Issues
                    });
                    multiResult.AllIssues = new List<RedmineIssueItem>(single.Issues);
                    multiResult.TotalConfirmedCount = single.ConfirmedCount;
                    multiResult.TotalFeedbackCount = single.FeedbackCount;
                    multiResult.TotalResolvedCount = single.ResolvedCount;
                    multiResult.TotalOtherOpenCount = single.OtherOpenCount;
                    multiResult.TotalOpenQaCount = single.TotalOpenQaCount;
                }

                return multiResult;
            }

            TryParseRedmineProjectUrl(config.BaseUrl, out string baseUrl, out string extractedSlug);
            string projectId = string.IsNullOrWhiteSpace(config.ProjectIdentifier)
                ? extractedSlug
                : config.ProjectIdentifier.Trim();
            string apiKey = config.ApiKey.Trim();
            string trackerName = string.IsNullOrWhiteSpace(config.QaTrackerName)
                ? "Q&A"
                : config.QaTrackerName.Trim();
            int moduleCfId = config.ModuleCustomFieldId > 0 ? config.ModuleCustomFieldId : 2;

            try
            {
                int? trackerId = await ResolveTrackerIdAsync(config).ConfigureAwait(false);
                multiResult.ResolvedTrackerId = trackerId;
                multiResult.PrimaryRedmineFilterUrl = BuildWebFilterUrl(baseUrl, projectId, trackerId, moduleCfId, string.Empty);

                // Tải trang đầu tất cả Q&A đang mở để kiểm tra total_count
                const int pageSize = 100;
                const int maxPages = 10;
                string firstPageUrl = BuildAllOpenQaApiUrl(baseUrl, projectId, trackerId, pageSize, 0);
                var (okFirst, statusFirst, bodyFirst, errFirst) = await SendGetAsync(firstPageUrl, apiKey).ConfigureAwait(false);
                if (!okFirst)
                {
                    multiResult.Success = false;
                    multiResult.ErrorMessage = FormatHttpError(statusFirst, errFirst);
                    return multiResult;
                }

                var firstRoot = JObject.Parse(bodyFirst);
                int totalCount = firstRoot["total_count"]?.Value<int>() ?? 0;

                if (totalCount <= pageSize * maxPages)
                {
                    var rawIssues = new List<JObject>();
                    CollectIssues(firstRoot["issues"] as JArray, rawIssues);

                    int offset = rawIssues.Count;
                    for (int page = 1; page < maxPages && offset < totalCount; page++)
                    {
                        string nextUrl = BuildAllOpenQaApiUrl(baseUrl, projectId, trackerId, pageSize, offset);
                        var (ok, statusCode, body, err) = await SendGetAsync(nextUrl, apiKey).ConfigureAwait(false);
                        if (!ok)
                        {
                            multiResult.Success = false;
                            multiResult.ErrorMessage = FormatHttpError(statusCode, err);
                            return multiResult;
                        }

                        var root = JObject.Parse(body);
                        var arr = root["issues"] as JArray;
                        if (arr == null || arr.Count == 0) break;

                        CollectIssues(arr, rawIssues);
                        offset += arr.Count;
                    }

                    var allOpenQa = new List<RedmineIssueItem>();
                    foreach (var issueObj in rawIssues)
                    {
                        if (!TryParseIssueItem(issueObj, baseUrl, trackerName, moduleCfId, out var item, out string issueProjectName))
                        {
                            continue;
                        }

                        if (string.IsNullOrEmpty(multiResult.ProjectName) && !string.IsNullOrEmpty(issueProjectName))
                        {
                            multiResult.ProjectName = issueProjectName;
                        }

                        allOpenQa.Add(item);
                    }

                    var uniqueAllIssues = new Dictionary<int, RedmineIssueItem>();
                    foreach (var kw in keywordList)
                    {
                        var summary = new RedmineModuleSummaryItem
                        {
                            ModuleKeyword = kw,
                            RedmineFilterUrl = BuildWebFilterUrl(baseUrl, projectId, trackerId, moduleCfId, kw)
                        };

                        foreach (var item in allOpenQa)
                        {
                            if (item.ModuleValue.IndexOf(kw, StringComparison.OrdinalIgnoreCase) < 0)
                            {
                                continue;
                            }

                            summary.Issues.Add(item);
                            IncrementModuleSummaryCount(item.StatusName, summary);
                            if (!uniqueAllIssues.ContainsKey(item.Id))
                            {
                                uniqueAllIssues[item.Id] = item;
                            }
                        }

                        summary.TotalOpenQaCount = summary.Issues.Count;
                        multiResult.ModuleSummaries.Add(summary);
                    }

                    multiResult.AllIssues = uniqueAllIssues.Values
                        .OrderByDescending(i => i.UpdatedOn ?? DateTime.MinValue)
                        .ThenByDescending(i => i.Id)
                        .ToList();
                }
                else
                {
                    // Fallback: Nếu dự án có > 1000 open Q&A, chạy song song từng Module (giới hạn 4 luồng)
                    using var gate = new SemaphoreSlim(4, 4);
                    var tasks = keywordList.Select(async kw =>
                    {
                        await gate.WaitAsync().ConfigureAwait(false);
                        try
                        {
                            return await SearchQaByModuleAsync(config, kw).ConfigureAwait(false);
                        }
                        finally
                        {
                            gate.Release();
                        }
                    }).ToArray();

                    var perModuleResults = await Task.WhenAll(tasks).ConfigureAwait(false);
                    var firstFailure = perModuleResults.FirstOrDefault(r => !r.Success);
                    if (firstFailure != null && perModuleResults.All(r => !r.Success))
                    {
                        multiResult.Success = false;
                        multiResult.ErrorMessage = firstFailure.ErrorMessage;
                        return multiResult;
                    }

                    var uniqueAllIssues = new Dictionary<int, RedmineIssueItem>();
                    foreach (var single in perModuleResults)
                    {
                        if (string.IsNullOrEmpty(multiResult.ProjectName) && !string.IsNullOrEmpty(single.ProjectName))
                        {
                            multiResult.ProjectName = single.ProjectName;
                        }

                        var summary = new RedmineModuleSummaryItem
                        {
                            ModuleKeyword = single.Keyword,
                            ConfirmedCount = single.ConfirmedCount,
                            FeedbackCount = single.FeedbackCount,
                            ResolvedCount = single.ResolvedCount,
                            OtherOpenCount = single.OtherOpenCount,
                            TotalOpenQaCount = single.TotalOpenQaCount,
                            RedmineFilterUrl = string.IsNullOrEmpty(single.RedmineFilterUrl)
                                ? BuildWebFilterUrl(baseUrl, projectId, trackerId, moduleCfId, single.Keyword)
                                : single.RedmineFilterUrl,
                            Issues = single.Issues
                        };
                        multiResult.ModuleSummaries.Add(summary);

                        foreach (var item in single.Issues)
                        {
                            if (!uniqueAllIssues.ContainsKey(item.Id))
                            {
                                uniqueAllIssues[item.Id] = item;
                            }
                        }
                    }

                    multiResult.AllIssues = uniqueAllIssues.Values
                        .OrderByDescending(i => i.UpdatedOn ?? DateTime.MinValue)
                        .ThenByDescending(i => i.Id)
                        .ToList();
                }

                if (string.IsNullOrEmpty(multiResult.ProjectName))
                {
                    multiResult.ProjectName = projectId;
                }

                int totalOriginalCount = 0;
                foreach (var item in multiResult.AllIssues)
                {
                    if (item.IsSplitClone) continue;
                    totalOriginalCount++;
                    if (string.Equals(item.StatusName, "Confirmed", StringComparison.OrdinalIgnoreCase))
                    {
                        multiResult.TotalConfirmedCount++;
                    }
                    else if (string.Equals(item.StatusName, "Feedback", StringComparison.OrdinalIgnoreCase))
                    {
                        multiResult.TotalFeedbackCount++;
                    }
                    else if (string.Equals(item.StatusName, "Resolved", StringComparison.OrdinalIgnoreCase))
                    {
                        multiResult.TotalResolvedCount++;
                    }
                    else
                    {
                        multiResult.TotalOtherOpenCount++;
                    }
                }

                multiResult.TotalOpenQaCount = totalOriginalCount;
                multiResult.TotalBugWeight = multiResult.AllIssues.Sum(i => i.EffectiveBugWeight);
                multiResult.Success = true;
                return multiResult;
            }
            catch (Exception ex)
            {
                multiResult.Success = false;
                multiResult.ErrorMessage = ex.Message;
                return multiResult;
            }
        }

        /// <summary>
        /// Nạp metadata của Project (Trackers, Versions, Assignees), có cache theo baseUrl|projectId.
        /// </summary>
        public static async Task<RedmineProjectMetadata> FetchProjectMetadataAsync(
            RedmineConnectionConfig config,
            bool forceRefresh = false)
        {
            var empty = new RedmineProjectMetadata();
            if (config == null || !config.IsConfigured) return empty;

            TryParseRedmineProjectUrl(config.BaseUrl, out string baseUrl, out string extractedSlug);
            string projectId = string.IsNullOrWhiteSpace(config.ProjectIdentifier)
                ? extractedSlug
                : config.ProjectIdentifier.Trim();
            string apiKey = config.ApiKey.Trim();
            string cacheKey = $"{baseUrl}|{projectId}";

            if (!forceRefresh && ProjectMetadataCache.TryGetValue(cacheKey, out var cached) && cached.Loaded)
            {
                return cached;
            }

            var meta = new RedmineProjectMetadata();

            async Task FetchProjectAndTrackersAsync()
            {
                try
                {
                    string projUrl = $"{baseUrl}/projects/{Uri.EscapeDataString(projectId)}.json?include=trackers";
                    var (ok, _, body, _) = await SendGetAsync(projUrl, apiKey).ConfigureAwait(false);
                    if (ok)
                    {
                        var root = JObject.Parse(body);
                        var projectObj = root["project"] as JObject;
                        if (projectObj != null)
                        {
                            meta.ProjectName = projectObj["name"]?.ToString() ?? projectId;
                            ParseLookupArray(projectObj["trackers"] as JArray, meta.Trackers);
                        }
                    }

                    if (meta.Trackers.Count == 0)
                    {
                        string globalUrl = $"{baseUrl}/trackers.json";
                        var (okGlobal, _, bodyGlobal, _) = await SendGetAsync(globalUrl, apiKey).ConfigureAwait(false);
                        if (okGlobal)
                        {
                            var rootGlobal = JObject.Parse(bodyGlobal);
                            ParseLookupArray(rootGlobal["trackers"] as JArray, meta.Trackers);
                        }
                    }

                    foreach (var t in meta.Trackers)
                    {
                        CacheTrackerId(baseUrl, projectId, t.Name, t.Id);
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[RedmineService.FetchProjectAndTrackers] Error: {ex.Message}");
                }
            }

            async Task FetchVersionsAsync()
            {
                try
                {
                    string verUrl = $"{baseUrl}/projects/{Uri.EscapeDataString(projectId)}/versions.json";
                    var (ok, _, body, _) = await SendGetAsync(verUrl, apiKey).ConfigureAwait(false);
                    if (!ok) return;

                    var root = JObject.Parse(body);
                    ParseLookupArray(root["versions"] as JArray, meta.Versions);
                    meta.Versions = meta.Versions
                        .OrderByDescending(v => v.Id)
                        .ToList();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[RedmineService.FetchVersions] Error: {ex.Message}");
                }
            }

            async Task FetchAssigneesAsync()
            {
                try
                {
                    string memUrl = $"{baseUrl}/projects/{Uri.EscapeDataString(projectId)}/memberships.json?limit=100";
                    var (ok, _, body, _) = await SendGetAsync(memUrl, apiKey).ConfigureAwait(false);
                    if (!ok) return;

                    var root = JObject.Parse(body);
                    var memberships = root["memberships"] as JArray;
                    if (memberships == null) return;

                    var seenUsers = new HashSet<int>();
                    var users = new List<RedmineLookupItem>();
                    foreach (var token in memberships)
                    {
                        if (token is not JObject mObj) continue;
                        var userObj = mObj["user"] as JObject;
                        if (userObj == null) continue;

                        int id = userObj["id"]?.Value<int>() ?? 0;
                        string name = userObj["name"]?.ToString()?.Trim() ?? string.Empty;
                        if (id > 0 && !string.IsNullOrWhiteSpace(name) && seenUsers.Add(id))
                        {
                            users.Add(new RedmineLookupItem { Id = id, Name = name });
                        }
                    }

                    meta.Assignees = users.OrderBy(u => u.Name, StringComparer.OrdinalIgnoreCase).ToList();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[RedmineService.FetchAssignees] Error: {ex.Message}");
                }
            }

            await Task.WhenAll(FetchProjectAndTrackersAsync(), FetchVersionsAsync(), FetchAssigneesAsync())
                .ConfigureAwait(false);

            meta.Loaded = meta.Trackers.Count > 0 || meta.Versions.Count > 0 || meta.Assignees.Count > 0 || !string.IsNullOrEmpty(meta.ProjectName);
            if (meta.Loaded)
            {
                ProjectMetadataCache[cacheKey] = meta;
            }

            return meta;
        }

        private static void ParseLookupArray(JArray? arr, List<RedmineLookupItem> target)
        {
            if (arr == null) return;
            var seen = new HashSet<int>(target.Select(t => t.Id));
            foreach (var token in arr)
            {
                if (token is not JObject obj) continue;
                int id = obj["id"]?.Value<int>() ?? 0;
                string name = obj["name"]?.ToString()?.Trim() ?? string.Empty;
                if (id > 0 && !string.IsNullOrWhiteSpace(name) && seen.Add(id))
                {
                    target.Add(new RedmineLookupItem { Id = id, Name = name });
                }
            }
        }

        /// <summary>
        /// Truy vấn issues đa điều kiện (Tracker, Status, Version, Assignee, UpdatedSince, Module(s)).
        /// </summary>
        public static async Task<RedmineMultiModuleSearchResult> SearchIssuesAsync(
            RedmineConnectionConfig config,
            RedmineIssueQuery query)
        {
            query ??= new RedmineIssueQuery();
            var keywordList = new List<string>();
            var seenKw = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (query.ModuleKeywords != null)
            {
                foreach (var kw in query.ModuleKeywords)
                {
                    string trimmed = kw?.Trim() ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(trimmed) && seenKw.Add(trimmed))
                    {
                        keywordList.Add(trimmed);
                    }
                }
            }

            var multiResult = new RedmineMultiModuleSearchResult
            {
                Keywords = keywordList
            };

            if (config == null || !config.IsConfigured)
            {
                multiResult.Success = false;
                multiResult.ErrorMessage = LocalizationService.Get("Redmine_MsgMissingConfig");
                return multiResult;
            }

            TryParseRedmineProjectUrl(config.BaseUrl, out string baseUrl, out string extractedSlug);
            string projectId = string.IsNullOrWhiteSpace(config.ProjectIdentifier)
                ? extractedSlug
                : config.ProjectIdentifier.Trim();
            string apiKey = config.ApiKey.Trim();
            int moduleCfId = config.ModuleCustomFieldId > 0 ? config.ModuleCustomFieldId : 2;

            string trackerName = query.TrackerName?.Trim() ?? string.Empty;
            int? trackerId = query.TrackerId;
            if (!trackerId.HasValue && !string.IsNullOrWhiteSpace(trackerName))
            {
                var tempCfg = config.Clone();
                tempCfg.QaTrackerName = trackerName;
                trackerId = await ResolveTrackerIdAsync(tempCfg).ConfigureAwait(false);
            }

            multiResult.ResolvedTrackerId = trackerId;
            string statusParam = query.StatusFilter switch
            {
                RedmineStatusFilter.Closed => "closed",
                RedmineStatusFilter.All => "*",
                _ => "open"
            };

            string phaseVal = query.PhaseFindBugValue?.Trim() ?? string.Empty;
            bool filterBugCf27 = IsBugTracker(trackerName);

            multiResult.PrimaryRedmineFilterUrl = BuildWebFilterUrl(
                baseUrl,
                projectId,
                trackerId,
                moduleCfId,
                keywordList.Count == 1 ? keywordList[0] : string.Empty,
                query.StatusFilter,
                query.VersionId,
                query.AssigneeId,
                query.UpdatedSince,
                phaseVal,
                filterBugCf27);

            try
            {
                const int pageSize = 100;
                const int maxPages = 10;

                if (keywordList.Count <= 1)
                {
                    string singleKw = keywordList.Count == 1 ? keywordList[0] : string.Empty;
                    var rawIssues = new List<JObject>();
                    int offset = 0;

                    for (int page = 0; page < maxPages; page++)
                    {
                        string queryUrl = BuildQueryIssuesApiUrl(
                            baseUrl,
                            projectId,
                            trackerId,
                            statusParam,
                            query.VersionId,
                            query.AssigneeId,
                            query.UpdatedSince,
                            moduleCfId,
                            singleKw,
                            pageSize,
                            offset,
                            phaseVal,
                            filterBugCf27);

                        var (ok, statusCode, body, err) = await SendGetAsync(queryUrl, apiKey).ConfigureAwait(false);
                        if (!ok)
                        {
                            multiResult.Success = false;
                            multiResult.ErrorMessage = FormatHttpError(statusCode, err);
                            return multiResult;
                        }

                        var root = JObject.Parse(body);
                        var arr = root["issues"] as JArray;
                        if (arr == null || arr.Count == 0) break;

                        CollectIssues(arr, rawIssues);
                        int totalCount = root["total_count"]?.Value<int>() ?? rawIssues.Count;
                        offset += arr.Count;
                        if (offset >= totalCount) break;
                    }

                    var filtered = new List<RedmineIssueItem>();
                    foreach (var issueObj in rawIssues)
                    {
                        if (!TryParseIssueItem(issueObj, baseUrl, trackerName, moduleCfId, out var item, out string issueProjectName))
                        {
                            continue;
                        }

                        if (!string.IsNullOrEmpty(singleKw) &&
                            !IsModuleMatch(item, singleKw))
                        {
                            continue;
                        }

                        if (!MatchesPhaseFindBugFilter(item, phaseVal) ||
                            !MatchesBugCf27Filter(item, filterBugCf27))
                        {
                            continue;
                        }

                        if (string.IsNullOrEmpty(multiResult.ProjectName) && !string.IsNullOrEmpty(issueProjectName))
                        {
                            multiResult.ProjectName = issueProjectName;
                        }

                        filtered.Add(item);
                    }

                    var expanded = ExpandMultiModuleBugItems(filtered, keywordList, filterBugCf27);
                    multiResult.AllIssues = expanded;
                    if (!string.IsNullOrEmpty(singleKw))
                    {
                        var summary = new RedmineModuleSummaryItem
                        {
                            ModuleKeyword = singleKw,
                            TotalOpenQaCount = expanded.Count(i => !i.IsSplitClone),
                            RedmineFilterUrl = multiResult.PrimaryRedmineFilterUrl,
                            Issues = expanded,
                            HasMultiModuleBonus = expanded.Any(i => i.IsSplitClone),
                            TotalBugWeight = expanded.Sum(i => i.EffectiveBugWeight)
                        };
                        foreach (var item in expanded)
                        {
                            if (!item.IsSplitClone)
                            {
                                IncrementModuleSummaryCount(item.StatusName, summary);
                            }
                        }
                        multiResult.ModuleSummaries.Add(summary);
                    }
                }
                else
                {
                    string firstPageUrl = BuildQueryIssuesApiUrl(
                        baseUrl,
                        projectId,
                        trackerId,
                        statusParam,
                        query.VersionId,
                        query.AssigneeId,
                        query.UpdatedSince,
                        moduleCfId,
                        string.Empty,
                        pageSize,
                        0,
                        phaseVal,
                        filterBugCf27);

                    var (okFirst, statusFirst, bodyFirst, errFirst) = await SendGetAsync(firstPageUrl, apiKey).ConfigureAwait(false);
                    if (!okFirst)
                    {
                        multiResult.Success = false;
                        multiResult.ErrorMessage = FormatHttpError(statusFirst, errFirst);
                        return multiResult;
                    }

                    var firstRoot = JObject.Parse(bodyFirst);
                    int totalCount = firstRoot["total_count"]?.Value<int>() ?? 0;

                    if (totalCount <= pageSize * maxPages)
                    {
                        var rawIssues = new List<JObject>();
                        CollectIssues(firstRoot["issues"] as JArray, rawIssues);

                        int offset = rawIssues.Count;
                        for (int page = 1; page < maxPages && offset < totalCount; page++)
                        {
                            string nextUrl = BuildQueryIssuesApiUrl(
                                baseUrl,
                                projectId,
                                trackerId,
                                statusParam,
                                query.VersionId,
                                query.AssigneeId,
                                query.UpdatedSince,
                                moduleCfId,
                                string.Empty,
                                pageSize,
                                offset,
                                phaseVal,
                                filterBugCf27);

                            var (ok, statusCode, body, err) = await SendGetAsync(nextUrl, apiKey).ConfigureAwait(false);
                            if (!ok)
                            {
                                multiResult.Success = false;
                                multiResult.ErrorMessage = FormatHttpError(statusCode, err);
                                return multiResult;
                            }

                            var root = JObject.Parse(body);
                            var arr = root["issues"] as JArray;
                            if (arr == null || arr.Count == 0) break;

                            CollectIssues(arr, rawIssues);
                            offset += arr.Count;
                        }

                        var allMatched = new List<RedmineIssueItem>();
                        foreach (var issueObj in rawIssues)
                        {
                            if (!TryParseIssueItem(issueObj, baseUrl, trackerName, moduleCfId, out var item, out string issueProjectName))
                            {
                                continue;
                            }

                            if (!MatchesPhaseFindBugFilter(item, phaseVal) ||
                                !MatchesBugCf27Filter(item, filterBugCf27))
                            {
                                continue;
                            }

                            if (string.IsNullOrEmpty(multiResult.ProjectName) && !string.IsNullOrEmpty(issueProjectName))
                            {
                                multiResult.ProjectName = issueProjectName;
                            }

                            allMatched.Add(item);
                        }

                        var expandedAll = ExpandMultiModuleBugItems(allMatched, keywordList, filterBugCf27);
                        var uniqueAllIssues = new Dictionary<string, RedmineIssueItem>(StringComparer.OrdinalIgnoreCase);
                        foreach (var kw in keywordList)
                        {
                            var summary = new RedmineModuleSummaryItem
                            {
                                ModuleKeyword = kw,
                                RedmineFilterUrl = BuildWebFilterUrl(
                                    baseUrl, projectId, trackerId, moduleCfId, kw,
                                    query.StatusFilter, query.VersionId, query.AssigneeId, query.UpdatedSince, phaseVal, filterBugCf27)
                            };

                            int originalCount = 0;
                            foreach (var item in expandedAll)
                            {
                                if (!IsModuleMatch(item, kw))
                                {
                                    continue;
                                }

                                summary.Issues.Add(item);
                                if (!item.IsSplitClone)
                                {
                                    IncrementModuleSummaryCount(item.StatusName, summary);
                                    originalCount++;
                                }
                                else
                                {
                                    summary.HasMultiModuleBonus = true;
                                }

                                summary.TotalBugWeight += item.EffectiveBugWeight;

                                string uniqKey = $"{item.Id}|{item.IsSplitClone}|{(item.IsSplitClone ? item.ModuleValue : string.Empty)}";
                                if (!uniqueAllIssues.ContainsKey(uniqKey))
                                {
                                    uniqueAllIssues[uniqKey] = item;
                                }
                            }

                            summary.TotalOpenQaCount = originalCount;
                            multiResult.ModuleSummaries.Add(summary);
                        }

                        multiResult.AllIssues = uniqueAllIssues.Values
                            .OrderByDescending(i => i.UpdatedOn ?? DateTime.MinValue)
                            .ThenByDescending(i => i.Id)
                            .ThenBy(i => i.IsSplitClone)
                            .ThenBy(i => i.ModuleValue, StringComparer.OrdinalIgnoreCase)
                            .ToList();
                    }
                    else
                    {
                        using var gate = new SemaphoreSlim(4, 4);
                        var tasks = keywordList.Select(async kw =>
                        {
                            await gate.WaitAsync().ConfigureAwait(false);
                            try
                            {
                                var subQuery = new RedmineIssueQuery
                                {
                                    TrackerId = trackerId,
                                    TrackerName = trackerName,
                                    StatusFilter = query.StatusFilter,
                                    VersionId = query.VersionId,
                                    AssigneeId = query.AssigneeId,
                                    UpdatedSince = query.UpdatedSince,
                                    PhaseFindBugValue = phaseVal,
                                    ModuleKeywords = new List<string> { kw }
                                };
                                return await SearchIssuesAsync(config, subQuery).ConfigureAwait(false);
                            }
                            finally
                            {
                                gate.Release();
                            }
                        }).ToArray();

                        var perModuleResults = await Task.WhenAll(tasks).ConfigureAwait(false);
                        var firstFailure = perModuleResults.FirstOrDefault(r => !r.Success);
                        if (firstFailure != null && perModuleResults.All(r => !r.Success))
                        {
                            multiResult.Success = false;
                            multiResult.ErrorMessage = firstFailure.ErrorMessage;
                            return multiResult;
                        }

                        var uniqueAllIssues = new Dictionary<string, RedmineIssueItem>(StringComparer.OrdinalIgnoreCase);
                        foreach (var sub in perModuleResults)
                        {
                            if (string.IsNullOrEmpty(multiResult.ProjectName) && !string.IsNullOrEmpty(sub.ProjectName))
                            {
                                multiResult.ProjectName = sub.ProjectName;
                            }

                            if (sub.ModuleSummaries.Count > 0)
                            {
                                multiResult.ModuleSummaries.Add(sub.ModuleSummaries[0]);
                            }

                            foreach (var item in sub.AllIssues)
                            {
                                string uniqKey = $"{item.Id}|{item.IsSplitClone}|{(item.IsSplitClone ? item.ModuleValue : string.Empty)}";
                                if (!uniqueAllIssues.ContainsKey(uniqKey))
                                {
                                    uniqueAllIssues[uniqKey] = item;
                                }
                            }
                        }

                        multiResult.AllIssues = uniqueAllIssues.Values
                            .OrderByDescending(i => i.UpdatedOn ?? DateTime.MinValue)
                            .ThenByDescending(i => i.Id)
                            .ThenBy(i => i.IsSplitClone)
                            .ThenBy(i => i.ModuleValue, StringComparer.OrdinalIgnoreCase)
                            .ToList();
                    }
                }

                if (string.IsNullOrEmpty(multiResult.ProjectName))
                {
                    multiResult.ProjectName = projectId;
                }

                int totalOriginalCount = 0;
                foreach (var item in multiResult.AllIssues)
                {
                    if (item.IsSplitClone) continue;
                    totalOriginalCount++;
                    if (string.Equals(item.StatusName, "Confirmed", StringComparison.OrdinalIgnoreCase))
                    {
                        multiResult.TotalConfirmedCount++;
                    }
                    else if (string.Equals(item.StatusName, "Feedback", StringComparison.OrdinalIgnoreCase))
                    {
                        multiResult.TotalFeedbackCount++;
                    }
                    else if (string.Equals(item.StatusName, "Resolved", StringComparison.OrdinalIgnoreCase))
                    {
                        multiResult.TotalResolvedCount++;
                    }
                    else
                    {
                        multiResult.TotalOtherOpenCount++;
                    }
                }

                multiResult.TotalOpenQaCount = totalOriginalCount;
                multiResult.TotalBugWeight = multiResult.AllIssues.Sum(i => i.EffectiveBugWeight);
                multiResult.Success = true;
                return multiResult;
            }
            catch (Exception ex)
            {
                multiResult.Success = false;
                multiResult.ErrorMessage = ex.Message;
                return multiResult;
            }
        }

        private static bool TryParseIssueItem(
            JObject issueObj,
            string baseUrl,
            string trackerName,
            int moduleCfId,
            out RedmineIssueItem item,
            out string issueProjectName)
        {
            item = new RedmineIssueItem();
            issueProjectName = string.Empty;

            string issueTrackerName = issueObj["tracker"]?["name"]?.ToString() ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(trackerName) &&
                !string.Equals(issueTrackerName, trackerName, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string moduleVal = string.Empty;
            string qaNoVal = string.Empty;
            string phaseFindBugRaw = string.Empty;
            string bugCf27Raw = string.Empty;
            string bugWeightRaw = string.Empty;
            var customFields = issueObj["custom_fields"] as JArray;
            if (customFields != null)
            {
                foreach (var cfToken in customFields)
                {
                    if (cfToken is not JObject cfObj) continue;
                    int cfId = cfObj["id"]?.Value<int>() ?? 0;
                    string cfName = cfObj["name"]?.ToString() ?? string.Empty;
                    string cfVal = cfObj["value"]?.ToString() ?? string.Empty;

                    if (cfId == moduleCfId)
                    {
                        moduleVal = cfVal;
                    }
                    else if (cfId == PhaseFindBugCustomFieldId ||
                             cfName.IndexOf("Phase find bug", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        phaseFindBugRaw = cfVal;
                    }
                    else if (cfId == BugFilterCustomFieldId)
                    {
                        bugCf27Raw = cfVal;
                    }
                    else if (cfId == BugWeightCustomFieldId ||
                             cfName.IndexOf("Bug Weight", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        bugWeightRaw = cfVal;
                    }
                    else if (string.IsNullOrEmpty(qaNoVal) &&
                             cfName.IndexOf("Q&A", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        qaNoVal = cfVal;
                    }
                }
            }

            int issueId = issueObj["id"]?.Value<int>() ?? 0;
            string statusName = issueObj["status"]?["name"]?.ToString() ?? string.Empty;
            bool isClosed = issueObj["status"]?["is_closed"]?.Value<bool>() ?? false;
            string priorityName = issueObj["priority"]?["name"]?.ToString() ?? string.Empty;
            string versionName = issueObj["fixed_version"]?["name"]?.ToString() ?? string.Empty;
            string categoryName = issueObj["category"]?["name"]?.ToString() ?? string.Empty;
            int doneRatio = issueObj["done_ratio"]?.Value<int>() ?? 0;
            string subject = issueObj["subject"]?.ToString() ?? string.Empty;
            string description = issueObj["description"]?.ToString() ?? string.Empty;
            string assignee = issueObj["assigned_to"]?["name"]?.ToString() ?? string.Empty;
            string author = issueObj["author"]?["name"]?.ToString() ?? string.Empty;
            issueProjectName = issueObj["project"]?["name"]?.ToString() ?? string.Empty;

            DateTime? updatedOn = null;
            if (DateTime.TryParse(issueObj["updated_on"]?.ToString() ?? string.Empty, out var parsedUpdated))
            {
                updatedOn = parsedUpdated.ToLocalTime();
            }

            DateTime? createdOn = null;
            if (DateTime.TryParse(issueObj["created_on"]?.ToString() ?? string.Empty, out var parsedCreated))
            {
                createdOn = parsedCreated.ToLocalTime();
            }

            DateTime? dueDate = null;
            if (DateTime.TryParse(issueObj["due_date"]?.ToString() ?? string.Empty, out var parsedDue))
            {
                dueDate = parsedDue;
            }

            var splitModules = SplitModuleNames(moduleVal, out bool isMultiModule);

            item = new RedmineIssueItem
            {
                Id = issueId,
                TrackerName = issueTrackerName,
                StatusName = statusName,
                IsClosed = isClosed,
                PriorityName = priorityName,
                VersionName = versionName,
                CategoryName = categoryName,
                DoneRatio = doneRatio,
                Subject = subject,
                Description = description,
                ModuleValue = moduleVal,
                SplitModules = splitModules,
                IsMultiModule = isMultiModule,
                PhaseFindBugRaw = phaseFindBugRaw,
                PhaseFindBug = ResolvePhaseFindBugLabel(phaseFindBugRaw),
                BugCf27Raw = bugCf27Raw,
                BugWeightRaw = bugWeightRaw,
                BugWeight = ParseBugWeight(bugWeightRaw),
                QaNo = qaNoVal,
                AssigneeName = assignee,
                AuthorName = author,
                CreatedOn = createdOn,
                DueDate = dueDate,
                UpdatedOn = updatedOn,
                IssueUrl = $"{baseUrl}/issues/{issueId}"
            };

            return true;
        }

        private static void IncrementStatusCount(string statusName, ref RedmineQaSearchResult result)
        {
            if (string.Equals(statusName, "Confirmed", StringComparison.OrdinalIgnoreCase))
            {
                result.ConfirmedCount++;
            }
            else if (string.Equals(statusName, "Feedback", StringComparison.OrdinalIgnoreCase))
            {
                result.FeedbackCount++;
            }
            else if (string.Equals(statusName, "Resolved", StringComparison.OrdinalIgnoreCase))
            {
                result.ResolvedCount++;
            }
            else
            {
                result.OtherOpenCount++;
            }
        }

        private static void IncrementModuleSummaryCount(string statusName, RedmineModuleSummaryItem summary)
        {
            if (string.Equals(statusName, "Confirmed", StringComparison.OrdinalIgnoreCase))
            {
                summary.ConfirmedCount++;
            }
            else if (string.Equals(statusName, "Feedback", StringComparison.OrdinalIgnoreCase))
            {
                summary.FeedbackCount++;
            }
            else if (string.Equals(statusName, "Resolved", StringComparison.OrdinalIgnoreCase))
            {
                summary.ResolvedCount++;
            }
            else
            {
                summary.OtherOpenCount++;
            }
        }

        private static void CollectIssues(JArray? arr, List<JObject> target)
        {
            if (arr == null) return;
            foreach (var token in arr)
            {
                if (token is JObject obj)
                {
                    target.Add(obj);
                }
            }
        }

        private static string BuildAllOpenQaApiUrl(
            string baseUrl,
            string projectId,
            int? trackerId,
            int limit,
            int offset)
        {
            string url = $"{baseUrl}/issues.json" +
                         $"?project_id={Uri.EscapeDataString(projectId)}" +
                         $"&status_id=open" +
                         $"&sort=updated_on:desc" +
                         $"&limit={limit}&offset={offset}";

            if (trackerId.HasValue)
            {
                url += $"&tracker_id={trackerId.Value}";
            }

            return url;
        }

        private static string BuildIssuesApiUrl(
            string baseUrl,
            string projectId,
            int? trackerId,
            int moduleCfId,
            string moduleKeyword,
            int limit,
            int offset)
        {
            string url = $"{baseUrl}/issues.json" +
                         $"?project_id={Uri.EscapeDataString(projectId)}" +
                         $"&status_id=open" +
                         $"&set_filter=1" +
                         $"&f[]=cf_{moduleCfId}" +
                         $"&op[cf_{moduleCfId}]=~" +
                         $"&v[cf_{moduleCfId}][]={Uri.EscapeDataString(moduleKeyword)}" +
                         $"&sort=updated_on:desc" +
                         $"&limit={limit}&offset={offset}";

            if (trackerId.HasValue)
            {
                url += $"&tracker_id={trackerId.Value}";
            }

            return url;
        }

        private static List<RedmineIssueItem> ExpandMultiModuleBugItems(
            List<RedmineIssueItem> items,
            List<string> keywordList,
            bool isBugTracker)
        {
            if (!isBugTracker || items.Count == 0) return items;

            var expanded = new List<RedmineIssueItem>(items.Count);
            foreach (var item in items)
            {
                expanded.Add(item);
                if (!item.IsMultiModule || item.SplitModules.Count == 0) continue;

                foreach (var mod in item.SplitModules)
                {
                    bool matchesAnyKeyword = keywordList.Count == 0 ||
                                             keywordList.Any(kw => IsModuleTokenMatch(mod, kw));
                    if (matchesAnyKeyword)
                    {
                        expanded.Add(item.CloneForSplitModule(mod));
                    }
                }
            }
            return expanded;
        }

        private static readonly char[] ModuleSeparators = new[] { ',', ';', '，', '、', '\r', '\n' };

        public static List<string> SplitModuleNames(string? moduleValue, out bool isMultiModule)
        {
            isMultiModule = false;
            var list = new List<string>();
            if (string.IsNullOrWhiteSpace(moduleValue)) return list;

            var rawParts = moduleValue!.Split(ModuleSeparators, StringSplitOptions.RemoveEmptyEntries);
            int nonEmptyCount = 0;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var part in rawParts)
            {
                string trimmed = part.Trim();
                if (string.IsNullOrWhiteSpace(trimmed)) continue;
                nonEmptyCount++;
                if (seen.Add(trimmed))
                {
                    list.Add(trimmed);
                }
            }

            isMultiModule = nonEmptyCount > 1;
            return list;
        }

        public static bool IsModuleTokenMatch(string? moduleToken, string? keyword)
        {
            string mod = moduleToken?.Trim() ?? string.Empty;
            string kw = keyword?.Trim() ?? string.Empty;
            if (string.IsNullOrEmpty(mod) || string.IsNullOrEmpty(kw)) return false;

            if (string.Equals(mod, kw, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (mod.Length > kw.Length &&
                mod.StartsWith(kw, StringComparison.OrdinalIgnoreCase) &&
                !char.IsLetterOrDigit(mod[kw.Length]))
            {
                return true;
            }

            return false;
        }

        public static bool IsModuleMatch(RedmineIssueItem item, string keyword)
        {
            if (string.IsNullOrWhiteSpace(keyword)) return true;

            if (item.IsSplitClone)
            {
                return IsModuleTokenMatch(item.ModuleValue, keyword);
            }

            if (item.IsMultiModule && item.SplitModules != null && item.SplitModules.Count > 0)
            {
                return item.SplitModules.Any(m => IsModuleTokenMatch(m, keyword));
            }

            return IsModuleTokenMatch(item.ModuleValue, keyword) ||
                   item.ModuleValue.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static double? ParseBugWeight(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            string trimmed = raw!.Trim();
            if (double.TryParse(trimmed, NumberStyles.Any, CultureInfo.InvariantCulture, out double val))
            {
                return val;
            }
            if (double.TryParse(trimmed, NumberStyles.Any, CultureInfo.CurrentCulture, out val))
            {
                return val;
            }
            return null;
        }

        private static bool IsBugTracker(string? trackerName) =>
            string.Equals(trackerName?.Trim(), "Bug", StringComparison.OrdinalIgnoreCase);

        private static bool MatchesBugCf27Filter(RedmineIssueItem item, bool filterBugCf27)
        {
            if (!filterBugCf27) return true;
            return string.Equals(item.BugCf27Raw?.Trim(), BugFilterCustomFieldValue, StringComparison.OrdinalIgnoreCase);
        }

        private static bool MatchesPhaseFindBugFilter(RedmineIssueItem item, string phaseValue)
        {
            if (string.IsNullOrWhiteSpace(phaseValue)) return true;
            if (string.IsNullOrWhiteSpace(item.PhaseFindBugRaw)) return false;

            string expectedLabel = ResolvePhaseFindBugLabel(phaseValue);
            return string.Equals(item.PhaseFindBugRaw.Trim(), phaseValue.Trim(), StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(item.PhaseFindBug.Trim(), expectedLabel, StringComparison.OrdinalIgnoreCase);
        }

        private static string BuildQueryIssuesApiUrl(
            string baseUrl,
            string projectId,
            int? trackerId,
            string statusParam,
            int? versionId,
            int? assigneeId,
            DateTime? updatedSince,
            int moduleCfId,
            string moduleKeyword,
            int limit,
            int offset,
            string phaseFindBugValue = "",
            bool filterBugCf27 = false)
        {
            string url = $"{baseUrl}/issues.json" +
                         $"?project_id={Uri.EscapeDataString(projectId)}" +
                         $"&status_id={Uri.EscapeDataString(statusParam)}" +
                         $"&sort=updated_on:desc" +
                         $"&limit={limit}&offset={offset}";

            if (trackerId.HasValue)
            {
                url += $"&tracker_id={trackerId.Value}";
            }

            if (versionId.HasValue)
            {
                url += $"&fixed_version_id={versionId.Value}";
            }

            if (assigneeId.HasValue)
            {
                url += $"&assigned_to_id={assigneeId.Value}";
            }

            if (updatedSince.HasValue)
            {
                url += $"&updated_on=%3E%3D{updatedSince.Value:yyyy-MM-dd}";
            }

            bool hasModule = !string.IsNullOrWhiteSpace(moduleKeyword);
            bool hasPhase = !string.IsNullOrWhiteSpace(phaseFindBugValue);
            if (hasModule || hasPhase || filterBugCf27)
            {
                url += "&set_filter=1";
            }

            if (hasModule)
            {
                url += $"&f[]=cf_{moduleCfId}" +
                       $"&op[cf_{moduleCfId}]=~" +
                       $"&v[cf_{moduleCfId}][]={Uri.EscapeDataString(moduleKeyword)}";
            }

            if (hasPhase)
            {
                string escapedPhase = Uri.EscapeDataString(phaseFindBugValue);
                url += $"&f[]=cf_{PhaseFindBugCustomFieldId}" +
                       $"&op[cf_{PhaseFindBugCustomFieldId}]=%3D" +
                       $"&v[cf_{PhaseFindBugCustomFieldId}][]={escapedPhase}" +
                       $"&cf_{PhaseFindBugCustomFieldId}={escapedPhase}";
            }

            if (filterBugCf27)
            {
                string escapedVal = Uri.EscapeDataString(BugFilterCustomFieldValue);
                url += $"&f[]=cf_{BugFilterCustomFieldId}" +
                       $"&op[cf_{BugFilterCustomFieldId}]=%3D" +
                       $"&v[cf_{BugFilterCustomFieldId}][]={escapedVal}" +
                       $"&cf_{BugFilterCustomFieldId}={escapedVal}";
            }

            return url;
        }

        public static string BuildWebFilterUrl(
            string baseUrl,
            string projectId,
            int? trackerId,
            int moduleCfId,
            string moduleKeyword)
        {
            return BuildWebFilterUrl(baseUrl, projectId, trackerId, moduleCfId, moduleKeyword, RedmineStatusFilter.Open, null, null, null, string.Empty, false);
        }

        public static string BuildWebFilterUrl(
            string baseUrl,
            string projectId,
            int? trackerId,
            int moduleCfId,
            string moduleKeyword,
            RedmineStatusFilter statusFilter,
            int? versionId,
            int? assigneeId,
            DateTime? updatedSince,
            string phaseFindBugValue = "",
            bool filterBugCf27 = false)
        {
            string url = $"{baseUrl}/projects/{Uri.EscapeDataString(projectId)}/issues" +
                         $"?utf8=%E2%9C%93&set_filter=1";

            string statusOp = statusFilter switch
            {
                RedmineStatusFilter.Closed => "c",
                RedmineStatusFilter.All => "*",
                _ => "o"
            };
            url += $"&f[]=status_id&op[status_id]={Uri.EscapeDataString(statusOp)}";

            if (trackerId.HasValue)
            {
                url += $"&f[]=tracker_id&op[tracker_id]=%3D&v[tracker_id][]={trackerId.Value}";
            }

            if (versionId.HasValue)
            {
                url += $"&f[]=fixed_version_id&op[fixed_version_id]=%3D&v[fixed_version_id][]={versionId.Value}";
            }

            if (assigneeId.HasValue)
            {
                url += $"&f[]=assigned_to_id&op[assigned_to_id]=%3D&v[assigned_to_id][]={assigneeId.Value}";
            }

            if (updatedSince.HasValue)
            {
                url += $"&f[]=updated_on&op[updated_on]=%3E%3D&v[updated_on][]={updatedSince.Value:yyyy-MM-dd}";
            }

            if (!string.IsNullOrWhiteSpace(moduleKeyword))
            {
                url += $"&f[]=cf_{moduleCfId}&op[cf_{moduleCfId}]=~&v[cf_{moduleCfId}][]={Uri.EscapeDataString(moduleKeyword)}";
            }

            if (!string.IsNullOrWhiteSpace(phaseFindBugValue))
            {
                url += $"&f[]=cf_{PhaseFindBugCustomFieldId}&op[cf_{PhaseFindBugCustomFieldId}]=%3D&v[cf_{PhaseFindBugCustomFieldId}][]={Uri.EscapeDataString(phaseFindBugValue)}";
            }

            if (filterBugCf27)
            {
                url += $"&f[]=cf_{BugFilterCustomFieldId}&op[cf_{BugFilterCustomFieldId}]=%3D&v[cf_{BugFilterCustomFieldId}][]={Uri.EscapeDataString(BugFilterCustomFieldValue)}";
            }

            return url;
        }

        private static async Task<int?> FetchTrackerIdFromGlobalAsync(string baseUrl, string apiKey, string trackerName)
        {
            string url = $"{baseUrl}/trackers.json";
            var (ok, _, body, _) = await SendGetAsync(url, apiKey).ConfigureAwait(false);
            if (!ok) return null;

            var root = JObject.Parse(body);
            return FindTrackerIdFromArray(root["trackers"] as JArray, trackerName);
        }

        private static int? FindTrackerIdFromArray(JArray? trackers, string trackerName)
        {
            if (trackers == null) return null;

            foreach (var token in trackers)
            {
                if (token is JObject obj)
                {
                    string name = obj["name"]?.ToString() ?? string.Empty;
                    if (string.Equals(name, trackerName, StringComparison.OrdinalIgnoreCase))
                    {
                        return obj["id"]?.Value<int>();
                    }
                }
            }

            return null;
        }

        private static string BuildTrackerCacheKey(string baseUrl, string projectId, string trackerName) =>
            $"{baseUrl}|{projectId}|{trackerName}";

        private static void CacheTrackerId(string baseUrl, string projectId, string trackerName, int trackerId)
        {
            TrackerIdCache[BuildTrackerCacheKey(baseUrl, projectId, trackerName)] = trackerId;
        }

        private static async Task<(bool Ok, HttpStatusCode StatusCode, string Body, string Error)> SendGetAsync(
            string url,
            string apiKey)
        {
            using var request = new HttpRequestMessage(HttpMethod.Get, url);
            request.Headers.Add("X-Redmine-API-Key", apiKey);
            request.Headers.Add("Accept", "application/json");

            using var response = await HttpClientInstance.SendAsync(request).ConfigureAwait(false);
            string body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);

            if (response.IsSuccessStatusCode)
            {
                return (true, response.StatusCode, body, string.Empty);
            }

            return (false, response.StatusCode, body, response.ReasonPhrase ?? string.Empty);
        }

        private static string FormatHttpError(HttpStatusCode statusCode, string reason)
        {
            return statusCode switch
            {
                HttpStatusCode.Unauthorized => LocalizationService.Get("Redmine_ErrUnauthorized"),
                HttpStatusCode.Forbidden => LocalizationService.Get("Redmine_ErrForbidden"),
                HttpStatusCode.NotFound => LocalizationService.Get("Redmine_ErrNotFound"),
                _ => LocalizationService.Get("Redmine_ErrHttpGeneral", (int)statusCode, reason)
            };
        }
    }
}

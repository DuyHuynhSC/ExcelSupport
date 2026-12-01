using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using ExcelSupport.Models;
using Newtonsoft.Json.Linq;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;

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

        private static readonly Regex ProjectUrlRegex = new Regex(
            @"^(https?://[^/]+)/projects/([^/?#]+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        static RedmineService()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            HttpClientInstance = new HttpClient
            {
                Timeout = TimeSpan.FromSeconds(15)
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
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineService.ExtractActiveCellKeyword] ActiveCell error: {ex.Message}");
            }

            var keywords = ProjectDocumentLauncherService.ExtractKeywordsFromSelection(app);
            return keywords.FirstOrDefault() ?? string.Empty;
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
                    string issueTrackerName = issueObj["tracker"]?["name"]?.ToString() ?? string.Empty;
                    if (!string.Equals(issueTrackerName, trackerName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    string moduleVal = string.Empty;
                    string qaNoVal = string.Empty;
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
                            else if (string.IsNullOrEmpty(qaNoVal) &&
                                     cfName.IndexOf("Q&A", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                qaNoVal = cfVal;
                            }
                        }
                    }

                    if (moduleVal.IndexOf(result.Keyword, StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        continue;
                    }

                    int issueId = issueObj["id"]?.Value<int>() ?? 0;
                    string statusName = issueObj["status"]?["name"]?.ToString() ?? string.Empty;
                    bool isClosed = issueObj["status"]?["is_closed"]?.Value<bool>() ?? false;
                    string subject = issueObj["subject"]?.ToString() ?? string.Empty;
                    string assignee = issueObj["assigned_to"]?["name"]?.ToString() ?? string.Empty;
                    string author = issueObj["author"]?["name"]?.ToString() ?? string.Empty;

                    if (string.IsNullOrEmpty(result.ProjectName))
                    {
                        result.ProjectName = issueObj["project"]?["name"]?.ToString() ?? projectId;
                    }

                    DateTime? updatedOn = null;
                    string updatedRaw = issueObj["updated_on"]?.ToString() ?? string.Empty;
                    if (DateTime.TryParse(updatedRaw, out var parsedDate))
                    {
                        updatedOn = parsedDate.ToLocalTime();
                    }

                    filtered.Add(new RedmineIssueItem
                    {
                        Id = issueId,
                        TrackerName = issueTrackerName,
                        StatusName = statusName,
                        IsClosed = isClosed,
                        Subject = subject,
                        ModuleValue = moduleVal,
                        QaNo = qaNoVal,
                        AssigneeName = assignee,
                        AuthorName = author,
                        UpdatedOn = updatedOn,
                        IssueUrl = $"{baseUrl}/issues/{issueId}"
                    });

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

        public static string BuildWebFilterUrl(
            string baseUrl,
            string projectId,
            int? trackerId,
            int moduleCfId,
            string moduleKeyword)
        {
            string url = $"{baseUrl}/projects/{Uri.EscapeDataString(projectId)}/issues" +
                         $"?utf8=%E2%9C%93&set_filter=1" +
                         $"&f[]=status_id&op[status_id]=o";

            if (trackerId.HasValue)
            {
                url += $"&f[]=tracker_id&op[tracker_id]=%3D&v[tracker_id][]={trackerId.Value}";
            }

            url += $"&f[]=cf_{moduleCfId}&op[cf_{moduleCfId}]=~&v[cf_{moduleCfId}][]={Uri.EscapeDataString(moduleKeyword)}";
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

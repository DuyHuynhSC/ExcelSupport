using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using ExcelDna.Integration;
using ExcelSupport.Host;
using ExcelSupport.Models;
using Microsoft.Office.Interop.Excel;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace ExcelSupport.Services
{
    /// <summary>
    /// Service xuất danh sách Redmine Issues ra Sheet Excel mới và Smart Upsert vào Sheet hiện tại
    /// (bảo toàn 100% các cột ghi chú nội bộ của team).
    /// </summary>
    public static class RedmineExcelExportService
    {
        private enum RedmineColumnField
        {
            Id,
            Tracker,
            Status,
            Priority,
            BugWeight,
            Module,
            PhaseFindBug,
            QaNo,
            Subject,
            Assignee,
            Author,
            Version,
            DoneRatio,
            UpdatedOn,
            CreatedOn,
            DueDate,
            Description
        }

        private static readonly Dictionary<string, RedmineColumnField> HeaderAliasMap = BuildHeaderAliasMap();

        private static Dictionary<string, RedmineColumnField> BuildHeaderAliasMap()
        {
            var map = new Dictionary<string, RedmineColumnField>(StringComparer.OrdinalIgnoreCase);

            void AddAliases(RedmineColumnField field, params string[] aliases)
            {
                foreach (var alias in aliases)
                {
                    map[alias] = field;
                }
            }

            AddAliases(RedmineColumnField.Id, "#", "#id", "id", "issue id", "ticket id", "issue #", "ticket #", "mã ticket", "チケット#", "チケットid");
            AddAliases(RedmineColumnField.Tracker, "tracker", "loại", "トラッカー");
            AddAliases(RedmineColumnField.Status, "status", "trạng thái", "ステータス");
            AddAliases(RedmineColumnField.Priority, "priority", "độ ưu tiên", "優先度");
            AddAliases(RedmineColumnField.BugWeight, "bug weight", "weight", "trọng số bug", "バグ重み");
            AddAliases(RedmineColumnField.Module, "module", "mô-đun", "モジュール");
            AddAliases(RedmineColumnField.PhaseFindBug, "phase find bug", "phase", "giai đoạn phát hiện bug", "バグ検出工程");
            AddAliases(RedmineColumnField.QaNo, "q&a no", "qa no", "q&a", "số q&a", "q&a番号");
            AddAliases(RedmineColumnField.Subject, "subject", "tiêu đề", "題名");
            AddAliases(RedmineColumnField.Assignee, "assignee", "assigned to", "người xử lý", "担当者");
            AddAliases(RedmineColumnField.Author, "author", "người tạo", "作成者");
            AddAliases(RedmineColumnField.Version, "target version", "version", "phiên bản", "バージョン");
            AddAliases(RedmineColumnField.DoneRatio, "% done", "done", "done %", "tiến độ", "進捗率");
            AddAliases(RedmineColumnField.UpdatedOn, "updated on", "updated", "cập nhật", "更新日");
            AddAliases(RedmineColumnField.CreatedOn, "created on", "created", "ngày tạo", "作成日");
            AddAliases(RedmineColumnField.DueDate, "due date", "hạn", "期日");
            AddAliases(RedmineColumnField.Description, "description", "mô tả", "説明");

            return map;
        }

        public static string GetActiveSheetName()
        {
            try
            {
                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                if (app?.ActiveSheet is ExcelWorksheet ws)
                {
                    return ws.Name ?? string.Empty;
                }
            }
            catch { }
            return string.Empty;
        }

        public static Task<RedmineUpsertResult> ExportToNewSheetAsync(
            List<RedmineIssueItem> issues,
            RedmineExcelExportOptions options)
        {
            return RunOnExcelMacroAsync(app => ExecuteExportToNewSheet(app, issues, options));
        }

        public static Task<RedmineUpsertResult> SmartUpsertToActiveSheetAsync(
            List<RedmineIssueItem> issues,
            RedmineExcelExportOptions options)
        {
            return RunOnExcelMacroAsync(app => ExecuteSmartUpsert(app, issues, options));
        }

        private static Task<RedmineUpsertResult> RunOnExcelMacroAsync(Func<ExcelApp, RedmineUpsertResult> work)
        {
            try
            {
                var app = AddInEvents.Instance?.ExcelAppInstance ?? (ExcelApp)ExcelDnaUtil.Application;
                if (app == null)
                {
                    return Task.FromResult(new RedmineUpsertResult
                    {
                        Success = false,
                        ErrorMessage = LocalizationService.Get("Redmine_ErrNoExcelApp", "Không tìm thấy phiên bản Excel đang hoạt động.")
                    });
                }

                return Task.FromResult(work(app));
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RedmineExcelExportService] COM execution error: {ex}");
                return Task.FromResult(new RedmineUpsertResult
                {
                    Success = false,
                    ErrorMessage = ex.Message
                });
            }
        }

        private static RedmineUpsertResult ExecuteExportToNewSheet(
            ExcelApp app,
            List<RedmineIssueItem> issues,
            RedmineExcelExportOptions options)
        {
            if (issues == null || issues.Count == 0)
            {
                return new RedmineUpsertResult
                {
                    Success = false,
                    ErrorMessage = LocalizationService.Get("Redmine_MsgNoIssuesFound")
                };
            }

            issues = issues.Where(i => !i.IsSplitClone).ToList();
            if (issues.Count == 0)
            {
                return new RedmineUpsertResult
                {
                    Success = false,
                    ErrorMessage = LocalizationService.Get("Redmine_MsgNoIssuesFound")
                };
            }

            options ??= new RedmineExcelExportOptions();

            bool prevScreenUpdating = true;
            bool prevEnableEvents = true;
            try { prevScreenUpdating = app.ScreenUpdating; } catch { }
            try { prevEnableEvents = app.EnableEvents; } catch { }

            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;

                ExcelWorkbook? wb = null;
                try { wb = app.ActiveWorkbook; } catch { }
                if (wb == null)
                {
                    wb = app.Workbooks.Add();
                }

                ExcelWorksheet ws = (ExcelWorksheet)wb.Worksheets.Add();
                string baseName = BuildSafeSheetNamePrefix(options);
                ws.Name = EnsureUniqueSheetName(wb, baseName);

                var columns = BuildExportColumnLayout(options, issues);
                int colCount = columns.Count;
                int rowCount = issues.Count + 1;

                var grid = new object[rowCount, colCount];
                for (int c = 0; c < colCount; c++)
                {
                    grid[0, c] = columns[c].Header;
                }

                for (int r = 0; r < issues.Count; r++)
                {
                    var issue = issues[r];
                    for (int c = 0; c < colCount; c++)
                    {
                        var colDef = columns[c];
                        grid[r + 1, c] = colDef.Field.HasValue
                            ? GetIssueFieldValue(issue, colDef.Field.Value)
                            : string.Empty;
                    }
                }

                ExcelRange topLeft = (ExcelRange)ws.Cells[1, 1];
                ExcelRange bottomRight = (ExcelRange)ws.Cells[rowCount, colCount];
                ExcelRange tableRange = ws.Range[topLeft, bottomRight];
                tableRange.Value2 = grid;

                // Gắn Hyperlink cho cột #ID
                int idColIdx = columns.FindIndex(c => c.Field == RedmineColumnField.Id);
                if (idColIdx >= 0)
                {
                    int excelIdCol = idColIdx + 1;
                    for (int r = 0; r < issues.Count; r++)
                    {
                        var issue = issues[r];
                        if (string.IsNullOrWhiteSpace(issue.IssueUrl)) continue;
                        try
                        {
                            ExcelRange cell = (ExcelRange)ws.Cells[r + 2, excelIdCol];
                            ws.Hyperlinks.Add(cell, issue.IssueUrl, Type.Missing, issue.Subject ?? string.Empty, $"#{issue.Id}");
                        }
                        catch { }
                    }
                }

                // Format Header
                ExcelRange headerRange = ws.Range[ws.Cells[1, 1], ws.Cells[1, colCount]];
                headerRange.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(30, 58, 138));
                headerRange.Font.Color = ColorTranslator.ToOle(Color.White);
                headerRange.Font.Bold = true;
                headerRange.HorizontalAlignment = XlHAlign.xlHAlignCenter;
                headerRange.VerticalAlignment = XlVAlign.xlVAlignCenter;
                headerRange.RowHeight = 24;

                // Viền mảnh toàn bảng
                ApplyThinBorders(tableRange);
                tableRange.VerticalAlignment = XlVAlign.xlVAlignCenter;

                // Tô màu Status, Priority & dòng tách từ Module dạng nối
                int statusColIdx = columns.FindIndex(c => c.Field == RedmineColumnField.Status);
                int priorityColIdx = columns.FindIndex(c => c.Field == RedmineColumnField.Priority);
                int splitFillOle = ColorTranslator.ToOle(Color.FromArgb(254, 226, 226)); // #FEE2E2
                int splitFontOle = ColorTranslator.ToOle(Color.FromArgb(185, 28, 28));   // #B91C1C
                for (int r = 0; r < issues.Count; r++)
                {
                    var issue = issues[r];
                    int excelRow = r + 2;

                    if (issue.IsSplitClone)
                    {
                        ExcelRange splitRowRange = ws.Range[ws.Cells[excelRow, 1], ws.Cells[excelRow, colCount]];
                        splitRowRange.Interior.Color = splitFillOle;
                        splitRowRange.Font.Color = splitFontOle;
                    }

                    if (statusColIdx >= 0)
                    {
                        Color? statusColor = GetStatusHighlightColor(issue.StatusName, issue.IsClosed);
                        if (statusColor.HasValue)
                        {
                            ((ExcelRange)ws.Cells[excelRow, statusColIdx + 1]).Interior.Color = ColorTranslator.ToOle(statusColor.Value);
                        }
                    }

                    if (priorityColIdx >= 0)
                    {
                        Color? priorityColor = GetPriorityHighlightColor(issue.PriorityName);
                        if (priorityColor.HasValue)
                        {
                            ((ExcelRange)ws.Cells[excelRow, priorityColIdx + 1]).Interior.Color = ColorTranslator.ToOle(priorityColor.Value);
                        }
                    }
                }

                // AutoFilter & Freeze Panes
                try { headerRange.AutoFilter(1, Type.Missing, XlAutoFilterOperator.xlAnd, Type.Missing, true); } catch { }

                ws.Activate();
                try
                {
                    var activeWindow = app.ActiveWindow;
                    if (activeWindow != null)
                    {
                        activeWindow.SplitRow = 1;
                        activeWindow.FreezePanes = true;
                    }
                }
                catch { }

                // AutoFit & giới hạn chiều rộng cột dài
                try
                {
                    tableRange.Columns.AutoFit();
                    for (int c = 0; c < colCount; c++)
                    {
                        ExcelRange colRange = (ExcelRange)ws.Columns[c + 1];
                        double currentWidth = Convert.ToDouble(colRange.ColumnWidth);
                        var field = columns[c].Field;
                        double maxWidth = field switch
                        {
                            RedmineColumnField.Subject => 55,
                            RedmineColumnField.Description => 60,
                            RedmineColumnField.Module => 28,
                            _ => 30
                        };

                        if (currentWidth > maxWidth)
                        {
                            colRange.ColumnWidth = maxWidth;
                        }
                        else if (currentWidth < 10)
                        {
                            colRange.ColumnWidth = 10;
                        }

                        if (field == RedmineColumnField.Subject || field == RedmineColumnField.Description)
                        {
                            colRange.WrapText = true;
                        }
                    }
                }
                catch { }

                return new RedmineUpsertResult
                {
                    Success = true,
                    TargetSheetName = ws.Name,
                    InsertedRows = issues.Count,
                    TotalRowsWritten = issues.Count
                };
            }
            finally
            {
                try { app.ScreenUpdating = prevScreenUpdating; } catch { }
                try { app.EnableEvents = prevEnableEvents; } catch { }
            }
        }

        private static RedmineUpsertResult ExecuteSmartUpsert(
            ExcelApp app,
            List<RedmineIssueItem> issues,
            RedmineExcelExportOptions options)
        {
            if (issues == null || issues.Count == 0)
            {
                return new RedmineUpsertResult
                {
                    Success = false,
                    ErrorMessage = LocalizationService.Get("Redmine_MsgNoIssuesFound")
                };
            }

            issues = issues.Where(i => !i.IsSplitClone).ToList();
            if (issues.Count == 0)
            {
                return new RedmineUpsertResult
                {
                    Success = false,
                    ErrorMessage = LocalizationService.Get("Redmine_MsgNoIssuesFound")
                };
            }

            options ??= new RedmineExcelExportOptions();

            ExcelWorksheet? ws = null;
            try { ws = app.ActiveSheet as ExcelWorksheet; } catch { }
            if (ws == null)
            {
                return new RedmineUpsertResult
                {
                    Success = false,
                    ErrorMessage = LocalizationService.Get("Redmine_UpsertErrNoActiveSheet", "Không tìm thấy Sheet đang mở để cập nhật.")
                };
            }

            bool prevScreenUpdating = true;
            bool prevEnableEvents = true;
            try { prevScreenUpdating = app.ScreenUpdating; } catch { }
            try { prevEnableEvents = app.EnableEvents; } catch { }

            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;

                ExcelRange usedRange = ws.UsedRange;
                int startRow = usedRange.Row;
                int startCol = usedRange.Column;
                int rowCount = usedRange.Rows.Count;
                int colCount = usedRange.Columns.Count;

                object? rawValues = usedRange.Value2;
                object[,] grid = NormalizeTo2DArray(rawValues, rowCount, colCount);

                // 1. Quét tối đa 5 dòng đầu để tìm Header chứa cột #ID
                int headerArrayRow = -1;
                var fieldToExcelCol = new Dictionary<RedmineColumnField, int>();
                int scanRows = Math.Min(5, rowCount);

                for (int r = 1; r <= scanRows; r++)
                {
                    var candidateMap = new Dictionary<RedmineColumnField, int>();
                    for (int c = 1; c <= colCount; c++)
                    {
                        string headerText = NormalizeHeaderText(grid[r, c]?.ToString());
                        if (string.IsNullOrEmpty(headerText)) continue;

                        if (HeaderAliasMap.TryGetValue(headerText, out var field) && !candidateMap.ContainsKey(field))
                        {
                            candidateMap[field] = startCol + c - 1;
                        }
                    }

                    if (candidateMap.ContainsKey(RedmineColumnField.Id))
                    {
                        headerArrayRow = r;
                        fieldToExcelCol = candidateMap;
                        break;
                    }
                }

                if (headerArrayRow < 0 || !fieldToExcelCol.TryGetValue(RedmineColumnField.Id, out int idExcelCol))
                {
                    return new RedmineUpsertResult
                    {
                        Success = false,
                        TargetSheetName = ws.Name,
                        ErrorMessage = LocalizationService.Get(
                            "Redmine_UpsertErrNoIdCol",
                            "Không tìm thấy cột #ID trong 5 dòng đầu của Sheet hiện tại. Hãy dùng 'Xuất Sheet Mới' hoặc đảm bảo dòng tiêu đề có cột '#ID'.")
                    };
                }

                int idArrayCol = idExcelCol - startCol + 1;

                // 2. Lập chỉ mục #ID -> dòng Excel (1-based)
                var existingRowById = new Dictionary<int, int>();
                int lastDataExcelRow = startRow + headerArrayRow - 1;

                for (int r = headerArrayRow + 1; r <= rowCount; r++)
                {
                    bool rowHasAnyContent = false;
                    for (int c = 1; c <= colCount; c++)
                    {
                        if (grid[r, c] != null && !string.IsNullOrWhiteSpace(grid[r, c].ToString()))
                        {
                            rowHasAnyContent = true;
                            break;
                        }
                    }

                    int excelRow = startRow + r - 1;
                    if (rowHasAnyContent)
                    {
                        lastDataExcelRow = excelRow;
                    }

                    if (TryParseIssueId(grid[r, idArrayCol], out int existingId) && !existingRowById.ContainsKey(existingId))
                    {
                        existingRowById[existingId] = excelRow;
                    }
                }

                int changedFillOle = ColorTranslator.ToOle(Color.FromArgb(254, 249, 195)); // #FEF9C3
                int insertedFillOle = ColorTranslator.ToOle(Color.FromArgb(220, 252, 231)); // #DCFCE7

                int updatedRows = 0;
                int unchangedRows = 0;
                int updatedCells = 0;
                var newIssuesToAppend = new List<RedmineIssueItem>();

                // 3. Upsert các ticket đã có
                foreach (var issue in issues)
                {
                    if (!existingRowById.TryGetValue(issue.Id, out int excelRow))
                    {
                        newIssuesToAppend.Add(issue);
                        continue;
                    }

                    int arrayRow = excelRow - startRow + 1;
                    bool rowChanged = false;

                    foreach (var kv in fieldToExcelCol)
                    {
                        if (kv.Key == RedmineColumnField.Id) continue;

                        int excelCol = kv.Value;
                        int arrayCol = excelCol - startCol + 1;
                        object newValue = GetIssueFieldValue(issue, kv.Key);
                        string oldNormalized = NormalizeCellComparison(grid[arrayRow, arrayCol]);
                        string newNormalized = NormalizeCellComparison(newValue);

                        if (!string.Equals(oldNormalized, newNormalized, StringComparison.Ordinal))
                        {
                            ExcelRange targetCell = (ExcelRange)ws.Cells[excelRow, excelCol];
                            targetCell.Value2 = newValue;
                            if (options.HighlightChanges)
                            {
                                targetCell.Interior.Color = changedFillOle;
                            }

                            updatedCells++;
                            rowChanged = true;
                        }
                    }

                    if (rowChanged)
                    {
                        updatedRows++;
                    }
                    else
                    {
                        unchangedRows++;
                    }
                }

                // 4. Nối thêm các ticket mới vào cuối bảng (chỉ ghi vào các cột Redmine đã map)
                int insertedRows = 0;
                if (newIssuesToAppend.Count > 0)
                {
                    int nextRow = lastDataExcelRow + 1;
                    int tableEndCol = startCol + colCount - 1;

                    foreach (var issue in newIssuesToAppend)
                    {
                        foreach (var kv in fieldToExcelCol)
                        {
                            int excelCol = kv.Value;
                            ExcelRange cell = (ExcelRange)ws.Cells[nextRow, excelCol];

                            if (kv.Key == RedmineColumnField.Id)
                            {
                                cell.Value2 = issue.Id;
                                if (!string.IsNullOrWhiteSpace(issue.IssueUrl))
                                {
                                    try
                                    {
                                        ws.Hyperlinks.Add(cell, issue.IssueUrl, Type.Missing, issue.Subject ?? string.Empty, $"#{issue.Id}");
                                    }
                                    catch { }
                                }
                            }
                            else
                            {
                                cell.Value2 = GetIssueFieldValue(issue, kv.Key);
                            }
                        }

                        ExcelRange newRowRange = ws.Range[ws.Cells[nextRow, startCol], ws.Cells[nextRow, tableEndCol]];
                        ApplyThinBorders(newRowRange);
                        if (options.HighlightChanges)
                        {
                            newRowRange.Interior.Color = insertedFillOle;
                        }

                        nextRow++;
                        insertedRows++;
                    }
                }

                return new RedmineUpsertResult
                {
                    Success = true,
                    TargetSheetName = ws.Name,
                    UpdatedRows = updatedRows,
                    InsertedRows = insertedRows,
                    UnchangedRows = unchangedRows,
                    UpdatedCells = updatedCells,
                    TotalRowsWritten = updatedRows + insertedRows
                };
            }
            finally
            {
                try { app.ScreenUpdating = prevScreenUpdating; } catch { }
                try { app.EnableEvents = prevEnableEvents; } catch { }
            }
        }

        private static List<(RedmineColumnField? Field, string Header)> BuildExportColumnLayout(
            RedmineExcelExportOptions options,
            List<RedmineIssueItem> issues)
        {
            bool includeBugWeight =
                string.Equals(options.TrackerLabel?.Trim(), "Bug", StringComparison.OrdinalIgnoreCase) ||
                issues.Any(i => i.BugWeight.HasValue || string.Equals(i.TrackerName?.Trim(), "Bug", StringComparison.OrdinalIgnoreCase));

            var cols = new List<(RedmineColumnField? Field, string Header)>
            {
                (RedmineColumnField.Id, "#ID"),
                (RedmineColumnField.Tracker, "Tracker"),
                (RedmineColumnField.Status, "Status"),
                (RedmineColumnField.Priority, "Priority")
            };

            if (includeBugWeight)
            {
                cols.Add((RedmineColumnField.BugWeight, "Bug Weight"));
            }

            cols.AddRange(new List<(RedmineColumnField? Field, string Header)>
            {
                (RedmineColumnField.Module, "Module"),
                (RedmineColumnField.PhaseFindBug, "Phase Find Bug"),
                (RedmineColumnField.QaNo, "Q&A No"),
                (RedmineColumnField.Subject, "Subject"),
                (RedmineColumnField.Assignee, "Assignee"),
                (RedmineColumnField.Author, "Author"),
                (RedmineColumnField.Version, "Target Version"),
                (RedmineColumnField.DoneRatio, "% Done"),
                (RedmineColumnField.UpdatedOn, "Updated On"),
                (RedmineColumnField.CreatedOn, "Created On")
            });

            if (options.IncludeDescription)
            {
                cols.Add((RedmineColumnField.Description, "Description"));
            }

            if (options.IncludeInternalNoteColumns)
            {
                cols.Add((null, "Internal Note"));
                cols.Add((null, "Spec Reflected"));
            }

            return cols;
        }

        private static object GetIssueFieldValue(RedmineIssueItem issue, RedmineColumnField field)
        {
            return field switch
            {
                RedmineColumnField.Id => issue.Id,
                RedmineColumnField.Tracker => issue.TrackerName ?? string.Empty,
                RedmineColumnField.Status => issue.StatusName ?? string.Empty,
                RedmineColumnField.Priority => issue.PriorityName ?? string.Empty,
                RedmineColumnField.BugWeight => issue.IsSplitClone
                    ? (object)1d
                    : (issue.IsMultiModule
                        ? (object)0d
                        : (issue.BugWeight.HasValue ? (object)issue.BugWeight.Value : string.Empty)),
                RedmineColumnField.Module => issue.ModuleValue ?? string.Empty,
                RedmineColumnField.PhaseFindBug => issue.PhaseFindBug ?? string.Empty,
                RedmineColumnField.QaNo => issue.QaNo ?? string.Empty,
                RedmineColumnField.Subject => issue.Subject ?? string.Empty,
                RedmineColumnField.Assignee => issue.AssigneeName ?? string.Empty,
                RedmineColumnField.Author => issue.AuthorName ?? string.Empty,
                RedmineColumnField.Version => issue.VersionName ?? string.Empty,
                RedmineColumnField.DoneRatio => issue.DoneRatio,
                RedmineColumnField.UpdatedOn => issue.UpdatedOnDisplay,
                RedmineColumnField.CreatedOn => issue.CreatedOnDisplay,
                RedmineColumnField.DueDate => issue.DueDateDisplay,
                RedmineColumnField.Description => issue.Description ?? string.Empty,
                _ => string.Empty
            };
        }

        private static string BuildSafeSheetNamePrefix(RedmineExcelExportOptions options)
        {
            string raw = !string.IsNullOrWhiteSpace(options.SuggestedSheetName)
                ? options.SuggestedSheetName
                : (!string.IsNullOrWhiteSpace(options.TrackerLabel)
                    ? $"Redmine_{options.TrackerLabel}_{DateTime.Now:MMdd}"
                    : $"Redmine_Issues_{DateTime.Now:MMdd}");

            string cleaned = Regex.Replace(raw, @"[\\/?*\[\]:]", "_").Trim();
            if (string.IsNullOrWhiteSpace(cleaned)) cleaned = "Redmine_Issues";
            if (cleaned.Length > 27) cleaned = cleaned.Substring(0, 27);
            return cleaned;
        }

        private static string EnsureUniqueSheetName(ExcelWorkbook wb, string baseName)
        {
            string candidate = baseName;
            int counter = 1;
            while (true)
            {
                bool exists = false;
                foreach (ExcelWorksheet sheet in wb.Worksheets)
                {
                    if (string.Equals(sheet.Name, candidate, StringComparison.OrdinalIgnoreCase))
                    {
                        exists = true;
                        break;
                    }
                }

                if (!exists) return candidate;

                string suffix = $"_{counter++}";
                int maxPrefix = Math.Max(1, 31 - suffix.Length);
                string prefix = baseName.Length > maxPrefix ? baseName.Substring(0, maxPrefix) : baseName;
                candidate = prefix + suffix;
            }
        }

        private static object[,] NormalizeTo2DArray(object? raw, int rowCount, int colCount)
        {
            if (raw is object[,] arr) return arr;

            var single = new object[Math.Max(1, rowCount), Math.Max(1, colCount)];
            if (raw != null)
            {
                single[0, 0] = raw;
            }

            // Chuyển về 1-based array để khớp hành vi UsedRange.Value2
            var oneBased = (object[,])Array.CreateInstance(typeof(object), new[] { Math.Max(1, rowCount), Math.Max(1, colCount) }, new[] { 1, 1 });
            if (raw != null)
            {
                oneBased[1, 1] = raw;
            }
            return oneBased;
        }

        private static string NormalizeHeaderText(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            return Regex.Replace(text!.Trim(), @"\s+", " ").ToLowerInvariant();
        }

        private static bool TryParseIssueId(object? raw, out int id)
        {
            id = 0;
            if (raw == null) return false;

            if (raw is double d)
            {
                if (d > 0 && d < int.MaxValue && Math.Abs(d - Math.Truncate(d)) < 0.0001)
                {
                    id = (int)d;
                    return true;
                }
                return false;
            }

            if (raw is int i && i > 0)
            {
                id = i;
                return true;
            }

            string text = raw.ToString()?.Trim().TrimStart('#') ?? string.Empty;
            return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out id) && id > 0;
        }

        private static string NormalizeCellComparison(object? val)
        {
            if (val == null) return string.Empty;
            if (val is double d)
            {
                return Math.Abs(d - Math.Truncate(d)) < 0.0001
                    ? ((long)Math.Truncate(d)).ToString(CultureInfo.InvariantCulture)
                    : d.ToString(CultureInfo.InvariantCulture);
            }
            return val.ToString()?.Trim() ?? string.Empty;
        }

        private static void ApplyThinBorders(ExcelRange range)
        {
            try
            {
                int borderColor = ColorTranslator.ToOle(Color.FromArgb(203, 213, 225)); // #CBD5E1
                foreach (XlBordersIndex edge in new[]
                {
                    XlBordersIndex.xlEdgeLeft,
                    XlBordersIndex.xlEdgeTop,
                    XlBordersIndex.xlEdgeBottom,
                    XlBordersIndex.xlEdgeRight,
                    XlBordersIndex.xlInsideVertical,
                    XlBordersIndex.xlInsideHorizontal
                })
                {
                    try
                    {
                        var border = range.Borders[edge];
                        border.LineStyle = XlLineStyle.xlContinuous;
                        border.Weight = XlBorderWeight.xlThin;
                        border.Color = borderColor;
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static Color? GetStatusHighlightColor(string statusName, bool isClosed)
        {
            if (isClosed || string.Equals(statusName, "Closed", StringComparison.OrdinalIgnoreCase))
                return Color.FromArgb(226, 232, 240); // Slate

            if (string.Equals(statusName, "Confirmed", StringComparison.OrdinalIgnoreCase))
                return Color.FromArgb(219, 234, 254); // Blue

            if (string.Equals(statusName, "Feedback", StringComparison.OrdinalIgnoreCase))
                return Color.FromArgb(254, 243, 199); // Amber

            if (string.Equals(statusName, "Resolved", StringComparison.OrdinalIgnoreCase))
                return Color.FromArgb(220, 252, 231); // Green

            return null;
        }

        private static Color? GetPriorityHighlightColor(string priorityName)
        {
            if (string.Equals(priorityName, "Immediate", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(priorityName, "Urgent", StringComparison.OrdinalIgnoreCase))
            {
                return Color.FromArgb(254, 226, 226); // Red light
            }

            if (string.Equals(priorityName, "High", StringComparison.OrdinalIgnoreCase))
            {
                return Color.FromArgb(255, 237, 213); // Orange light
            }

            return null;
        }
    }
}

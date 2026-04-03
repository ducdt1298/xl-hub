using System;
using System.Collections.ObjectModel;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using XlSpeedUp.Models;

namespace XlSpeedUp.Services
{
    internal sealed class ExcelInteropService : IDisposable
    {
        private readonly Excel.Application _application;
        private readonly Excel.AppEvents_Event _applicationEvents;
        private readonly object _refreshSync = new object();
        private bool _refreshQueued;
        private bool _disposed;

        public ExcelInteropService()
        {
            _application = (Excel.Application)ExcelDnaUtil.Application;
            _applicationEvents = (Excel.AppEvents_Event)_application;
            AttachEvents();
        }

        public event EventHandler WorkbookCatalogChanged;

        public event EventHandler SheetCatalogChanged;

        public event EventHandler ActiveWindowChanged;

        public int? GetActiveWindowHandle()
        {
            try
            {
                return _application?.ActiveWindow?.Hwnd;
            }
            catch (Exception)
            {
                return null;
            }
        }

        public string GetActiveWorkbookName()
        {
            try
            {
                return _application?.ActiveWorkbook?.Name;
            }
            catch (Exception exception)
            {
                TraceComError(nameof(GetActiveWorkbookName), exception);
                return null;
            }
        }

        public string GetActiveSheetName()
        {
            try
            {
                return (_application?.ActiveSheet as dynamic)?.Name as string;
            }
            catch (Exception exception)
            {
                TraceComError(nameof(GetActiveSheetName), exception);
                return null;
            }
        }

        public IReadOnlyList<WorkbookItem> GetAllWorkbooks()
        {
            var result = new List<WorkbookItem>();

            try
            {
                var activeWorkbookName = _application?.ActiveWorkbook?.Name;

                foreach (Excel.Workbook workbook in _application.Workbooks)
                {
                    if (workbook == null ||
                        workbook.Name.Equals("PERSONAL.XLSB", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    var fullPath = string.IsNullOrWhiteSpace(workbook.Path)
                        ? workbook.Name
                        : workbook.FullName;

                    result.Add(new WorkbookItem
                    {
                        Name = workbook.Name,
                        FullPath = fullPath,
                        IsActive = workbook.Name.Equals(activeWorkbookName, StringComparison.OrdinalIgnoreCase)
                    });
                }
            }
            catch (Exception exception)
            {
                TraceComError(nameof(GetAllWorkbooks), exception);
            }

            return result;
        }

        public IReadOnlyList<SheetItem> GetAllSheets(bool includeHiddenSheets)
        {
            var result = new List<SheetItem>();

            try
            {
                var workbook = _application?.ActiveWorkbook;
                if (workbook == null || workbook.Name.Equals("PERSONAL.XLSB", StringComparison.OrdinalIgnoreCase))
                {
                    return result;
                }

                var activeSheetName = (_application.ActiveSheet as dynamic)?.Name as string;
                var index = 1;

                foreach (object sheetObject in workbook.Sheets)
                {
                    var item = CreateSheetItem(sheetObject, index, activeSheetName);
                    if (item != null && (includeHiddenSheets || item.IsVisible))
                    {
                        result.Add(item);
                    }

                    index++;
                }
            }
            catch (Exception exception)
            {
                TraceComError(nameof(GetAllSheets), exception);
            }

            return result;
        }

        public void ActivateWorkbook(string workbookName)
        {
            if (string.IsNullOrWhiteSpace(workbookName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    FindWorkbook(workbookName)?.Activate();
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(ActivateWorkbook), exception);
                }

                QueueRefresh();
            });
        }

        public void CloseWorkbook(string workbookName)
        {
            if (string.IsNullOrWhiteSpace(workbookName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    FindWorkbook(workbookName)?.Close();
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(CloseWorkbook), exception);
                }

                QueueRefresh();
            });
        }

        public void ActivateSheet(string sheetName)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = _application?.ActiveWorkbook;
                    if (workbook != null)
                    {
                        foreach (object sheetObject in workbook.Sheets)
                        {
                            var name = (sheetObject as dynamic)?.Name as string;
                            if (sheetName.Equals(name, StringComparison.OrdinalIgnoreCase))
                            {
                                ((dynamic)sheetObject).Activate();
                                break;
                            }
                        }
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(ActivateSheet), exception);
                }

                QueueRefresh();
            });
        }

        public void MoveSheet(int fromIndex, int toIndex, bool insertAfterTarget)
        {
            if (fromIndex <= 0 || toIndex <= 0 || fromIndex == toIndex)
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = _application?.ActiveWorkbook;
                    if (workbook == null)
                    {
                        return;
                    }

                    var sheets = workbook.Sheets;
                    if (fromIndex > sheets.Count || toIndex > sheets.Count)
                    {
                        return;
                    }

                    dynamic sourceSheet = sheets[fromIndex];
                    dynamic targetSheet = sheets[toIndex];

                    if (insertAfterTarget)
                    {
                        sourceSheet.Move(After: targetSheet);
                    }
                    else
                    {
                        sourceSheet.Move(Before: targetSheet);
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(MoveSheet), exception);
                }

                QueueRefresh();
            });
        }

        public void RenameSheet(string oldName, string newName)
        {
            if (string.IsNullOrWhiteSpace(oldName) || string.IsNullOrWhiteSpace(newName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var sheet = FindSheetByName(oldName);
                    if (sheet != null)
                    {
                        ((dynamic)sheet).Name = newName.Trim();
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(RenameSheet), exception);
                }

                QueueRefresh();
            });
        }

        public void DeleteSheet(string sheetName)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var sheet = FindSheetByName(sheetName);
                    if (sheet != null)
                    {
                        ((dynamic)sheet).Delete();
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(DeleteSheet), exception);
                }

                QueueRefresh();
            });
        }

        public void DuplicateSheet(string sheetName)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var sheet = FindSheetByName(sheetName);
                    if (sheet != null)
                    {
                        ((dynamic)sheet).Copy(After: sheet);
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(DuplicateSheet), exception);
                }

                QueueRefresh();
            });
        }

        public void SearchCells(
            SearchMatchOptions options,
            Action<IReadOnlyList<SearchResultItem>> onCompleted)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (_disposed)
                {
                    return;
                }

                var results = FindMatches(options);
                try
                {
                    onCompleted?.Invoke(results);
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(SearchCells), exception);
                }
            });
        }

        public void ActivateSearchResult(SearchResultItem result)
        {
            if (result == null ||
                string.IsNullOrWhiteSpace(result.WorkbookName) ||
                string.IsNullOrWhiteSpace(result.SheetName) ||
                string.IsNullOrWhiteSpace(result.CellAddress))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbook(result.WorkbookName);
                    var worksheet = FindWorksheet(workbook, result.SheetName);
                    var cell = worksheet?.Range[result.CellAddress];
                    if (cell == null)
                    {
                        return;
                    }

                    workbook?.Activate();
                    worksheet.Activate();
                    cell.Select();
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(ActivateSearchResult), exception);
                }

                QueueRefresh();
            });
        }

        public void ReplaceMatch(
            SearchResultItem result,
            SearchMatchOptions options,
            string replacementText)
        {
            if (result == null ||
                string.IsNullOrWhiteSpace(result.WorkbookName) ||
                string.IsNullOrWhiteSpace(result.SheetName) ||
                string.IsNullOrWhiteSpace(result.CellAddress))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbook(result.WorkbookName);
                    var worksheet = FindWorksheet(workbook, result.SheetName);
                    var cell = worksheet?.Range[result.CellAddress];
                    ReplaceCellText(cell, options, replacementText);
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(ReplaceMatch), exception);
                }

                QueueRefresh();
            });
        }

        public void ReplaceAllMatches(SearchMatchOptions options, string replacementText)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    foreach (var worksheet in EnumerateSearchWorksheets(options))
                    {
                        ReplaceWorksheetMatches(worksheet, options, replacementText);
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(ReplaceAllMatches), exception);
                }

                QueueRefresh();
            });
        }

        public void QueueRefresh()
        {
            lock (_refreshSync)
            {
                if (_refreshQueued || _disposed)
                {
                    return;
                }

                _refreshQueued = true;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                lock (_refreshSync)
                {
                    _refreshQueued = false;

                    if (_disposed)
                    {
                        return;
                    }
                }

                RaiseEventSafely(WorkbookCatalogChanged, nameof(WorkbookCatalogChanged));
                RaiseEventSafely(SheetCatalogChanged, nameof(SheetCatalogChanged));
                RaiseEventSafely(ActiveWindowChanged, nameof(ActiveWindowChanged));
            });
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            DetachEvents();
        }

        private void AttachEvents()
        {
            _applicationEvents.WorkbookOpen += OnWorkbookOpen;
            _applicationEvents.NewWorkbook += OnNewWorkbook;
            _applicationEvents.WorkbookBeforeClose += OnWorkbookBeforeClose;
            _applicationEvents.WorkbookActivate += OnWorkbookActivate;
            _applicationEvents.WorkbookAfterSave += OnWorkbookAfterSave;
            _applicationEvents.SheetActivate += OnSheetActivate;
            _applicationEvents.SheetDeactivate += OnSheetDeactivate;
            _applicationEvents.WorkbookNewSheet += OnWorkbookNewSheet;
            _applicationEvents.WindowActivate += OnWindowActivate;
        }

        private void DetachEvents()
        {
            try
            {
                _applicationEvents.WorkbookOpen -= OnWorkbookOpen;
                _applicationEvents.NewWorkbook -= OnNewWorkbook;
                _applicationEvents.WorkbookBeforeClose -= OnWorkbookBeforeClose;
                _applicationEvents.WorkbookActivate -= OnWorkbookActivate;
                _applicationEvents.WorkbookAfterSave -= OnWorkbookAfterSave;
                _applicationEvents.SheetActivate -= OnSheetActivate;
                _applicationEvents.SheetDeactivate -= OnSheetDeactivate;
                _applicationEvents.WorkbookNewSheet -= OnWorkbookNewSheet;
                _applicationEvents.WindowActivate -= OnWindowActivate;
            }
            catch (Exception)
            {
            }
        }

        private Excel.Workbook FindWorkbook(string workbookName)
        {
            return _application.Workbooks
                .Cast<Excel.Workbook>()
                .FirstOrDefault(workbook => workbook.Name.Equals(workbookName, StringComparison.OrdinalIgnoreCase));
        }

        private object FindSheetByName(string sheetName)
        {
            var workbook = _application?.ActiveWorkbook;
            if (workbook == null)
            {
                return null;
            }

            foreach (object sheetObject in workbook.Sheets)
            {
                try
                {
                    var name = (sheetObject as dynamic)?.Name as string;
                    if (sheetName.Equals(name, StringComparison.OrdinalIgnoreCase))
                    {
                        return sheetObject;
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(FindSheetByName), exception);
                }
            }

            return null;
        }

        private Excel.Worksheet FindWorksheet(Excel.Workbook workbook, string sheetName)
        {
            if (workbook == null || string.IsNullOrWhiteSpace(sheetName))
            {
                return null;
            }

            foreach (object sheetObject in workbook.Sheets)
            {
                try
                {
                    if (sheetObject is Excel.Worksheet worksheet &&
                        sheetName.Equals(worksheet.Name, StringComparison.OrdinalIgnoreCase))
                    {
                        return worksheet;
                    }
                }
                catch (Exception exception)
                {
                    TraceComError(nameof(FindWorksheet), exception);
                }
            }

            return null;
        }

        private static SheetItem CreateSheetItem(object sheetObject, int index, string activeSheetName)
        {
            if (sheetObject == null)
            {
                return null;
            }

            try
            {
                var name = (sheetObject as dynamic)?.Name as string;
                if (string.IsNullOrWhiteSpace(name))
                {
                    return null;
                }

                var isVisible = true;
                try
                {
                    isVisible = Convert.ToInt32(((dynamic)sheetObject).Visible) ==
                                (int)Excel.XlSheetVisibility.xlSheetVisible;
                }
                catch (Exception)
                {
                    isVisible = true;
                }

                return new SheetItem
                {
                    Name = name,
                    EditName = name,
                    Index = index,
                    IsVisible = isVisible,
                    IsActive = name.Equals(activeSheetName, StringComparison.OrdinalIgnoreCase)
                };
            }
            catch (Exception exception)
            {
                TraceComError(nameof(CreateSheetItem), exception);
                return null;
            }
        }

        [Conditional("DEBUG")]
        private static void TraceComError(string operation, Exception exception)
        {
            Debug.WriteLine($"[XL SpeedUp] {operation} failed: {exception}");
        }

        private void RaiseEventSafely(EventHandler eventHandler, string eventName)
        {
            if (eventHandler == null)
            {
                return;
            }

            foreach (EventHandler handler in eventHandler.GetInvocationList())
            {
                try
                {
                    handler(this, EventArgs.Empty);
                }
                catch (Exception exception)
                {
                    TraceComError(eventName, exception);
                }
            }
        }

        private IReadOnlyList<SearchResultItem> FindMatches(SearchMatchOptions options)
        {
            var results = new List<SearchResultItem>();
            if (options == null || string.IsNullOrWhiteSpace(options.Query))
            {
                return results;
            }

            try
            {
                foreach (var worksheet in EnumerateSearchWorksheets(options))
                {
                    AppendWorksheetMatches(worksheet, options, results);
                }
            }
            catch (Exception exception)
            {
                TraceComError(nameof(FindMatches), exception);
            }

            return results;
        }

        private IEnumerable<Excel.Worksheet> EnumerateSearchWorksheets(SearchMatchOptions options)
        {
            var workbook = _application?.ActiveWorkbook;
            if (workbook == null ||
                workbook.Name.Equals("PERSONAL.XLSB", StringComparison.OrdinalIgnoreCase))
            {
                yield break;
            }

            if (options?.Scope == SearchScope.Sheet)
            {
                if (_application?.ActiveSheet is Excel.Worksheet activeWorksheet)
                {
                    yield return activeWorksheet;
                }

                yield break;
            }

            foreach (object sheetObject in workbook.Sheets)
            {
                if (sheetObject is Excel.Worksheet worksheet)
                {
                    yield return worksheet;
                }
            }
        }

        private void AppendWorksheetMatches(
            Excel.Worksheet worksheet,
            SearchMatchOptions options,
            IList<SearchResultItem> results)
        {
            if (worksheet == null)
            {
                return;
            }

            try
            {
                var usedRange = worksheet.UsedRange;
                foreach (Excel.Range cell in usedRange.Cells)
                {
                    var cellText = GetCellSearchText(cell);
                    var spans = FindMatchSpans(cellText, options);
                    if (spans.Count == 0)
                    {
                        continue;
                    }

                    var result = new SearchResultItem
                    {
                        WorkbookName = worksheet.Parent?.Name,
                        SheetName = worksheet.Name,
                        CellAddress = cell.Address[RowAbsolute: false, ColumnAbsolute: false],
                        RowNumber = cell.Row
                    };

                    foreach (var segment in BuildSearchSegments(cellText, spans))
                    {
                        result.ValueSegments.Add(segment);
                    }

                    results.Add(result);
                }
            }
            catch (Exception exception)
            {
                TraceComError(nameof(AppendWorksheetMatches), exception);
            }
        }

        private void ReplaceWorksheetMatches(
            Excel.Worksheet worksheet,
            SearchMatchOptions options,
            string replacementText)
        {
            if (worksheet == null)
            {
                return;
            }

            try
            {
                var usedRange = worksheet.UsedRange;
                foreach (Excel.Range cell in usedRange.Cells)
                {
                    ReplaceCellText(cell, options, replacementText);
                }
            }
            catch (Exception exception)
            {
                TraceComError(nameof(ReplaceWorksheetMatches), exception);
            }
        }

        private void ReplaceCellText(
            Excel.Range cell,
            SearchMatchOptions options,
            string replacementText)
        {
            if (cell == null || options == null || string.IsNullOrWhiteSpace(options.Query))
            {
                return;
            }

            try
            {
                var sourceText = GetCellSearchText(cell);
                var spans = FindMatchSpans(sourceText, options);
                if (spans.Count == 0)
                {
                    return;
                }

                var updatedText = ReplaceBySpans(sourceText, spans, replacementText ?? string.Empty);
                if (!string.Equals(sourceText, updatedText, StringComparison.Ordinal))
                {
                    cell.Value2 = updatedText;
                }
            }
            catch (Exception exception)
            {
                TraceComError(nameof(ReplaceCellText), exception);
            }
        }

        private static string GetCellSearchText(Excel.Range cell)
        {
            try
            {
                return Convert.ToString(cell?.Text, CultureInfo.CurrentCulture) ?? string.Empty;
            }
            catch (Exception exception)
            {
                TraceComError(nameof(GetCellSearchText), exception);
                return string.Empty;
            }
        }

        private static string NormalizeResultValueText(string text)
        {
            return (text ?? string.Empty)
                .Replace("\r\n", " ")
                .Replace('\r', ' ')
                .Replace('\n', ' ');
        }

        private static IReadOnlyList<SearchTextSpan> FindMatchSpans(
            string sourceText,
            SearchMatchOptions options)
        {
            var spans = new List<SearchTextSpan>();
            if (string.IsNullOrEmpty(sourceText) || options == null || string.IsNullOrWhiteSpace(options.Query))
            {
                return spans;
            }

            var normalizedSource = NormalizeSearchText(
                sourceText,
                options.IsMatchCase,
                options.IsAccentInsensitive,
                out var sourceIndexMap);
            var normalizedQuery = NormalizeSearchText(
                options.Query,
                options.IsMatchCase,
                options.IsAccentInsensitive,
                out _);

            if (string.IsNullOrEmpty(normalizedSource) || string.IsNullOrEmpty(normalizedQuery))
            {
                return spans;
            }

            var searchIndex = 0;
            while (searchIndex < normalizedSource.Length)
            {
                var matchIndex = normalizedSource.IndexOf(normalizedQuery, searchIndex, StringComparison.Ordinal);
                if (matchIndex < 0)
                {
                    break;
                }

                var sourceStart = sourceIndexMap[matchIndex];
                var sourceEndExclusive = sourceIndexMap[matchIndex + normalizedQuery.Length - 1] + 1;
                spans.Add(new SearchTextSpan(sourceStart, sourceEndExclusive - sourceStart));
                searchIndex = matchIndex + Math.Max(1, normalizedQuery.Length);
            }

            return spans;
        }

        private static IReadOnlyList<SearchResultSegment> BuildSearchSegments(
            string sourceText,
            IReadOnlyList<SearchTextSpan> spans)
        {
            var segments = new Collection<SearchResultSegment>();
            if (string.IsNullOrEmpty(sourceText) || spans == null || spans.Count == 0)
            {
                segments.Add(new SearchResultSegment
                {
                    Text = NormalizeResultValueText(sourceText),
                    IsMatch = false
                });
                return segments;
            }

            var cursor = 0;
            foreach (var span in spans.OrderBy(item => item.StartIndex))
            {
                if (span.StartIndex > cursor)
                {
                    segments.Add(new SearchResultSegment
                    {
                        Text = NormalizeResultValueText(
                            sourceText.Substring(cursor, span.StartIndex - cursor)),
                        IsMatch = false
                    });
                }

                if (span.Length > 0 && span.StartIndex + span.Length <= sourceText.Length)
                {
                    segments.Add(new SearchResultSegment
                    {
                        Text = NormalizeResultValueText(
                            sourceText.Substring(span.StartIndex, span.Length)),
                        IsMatch = true
                    });
                }

                cursor = Math.Max(cursor, span.StartIndex + span.Length);
            }

            if (cursor < sourceText.Length)
            {
                segments.Add(new SearchResultSegment
                {
                    Text = NormalizeResultValueText(sourceText.Substring(cursor)),
                    IsMatch = false
                });
            }

            return segments;
        }

        private static string ReplaceBySpans(
            string sourceText,
            IReadOnlyList<SearchTextSpan> spans,
            string replacementText)
        {
            if (string.IsNullOrEmpty(sourceText) || spans == null || spans.Count == 0)
            {
                return sourceText ?? string.Empty;
            }

            var output = new StringBuilder();
            var cursor = 0;
            foreach (var span in spans.OrderBy(item => item.StartIndex))
            {
                if (span.StartIndex > cursor)
                {
                    output.Append(sourceText, cursor, span.StartIndex - cursor);
                }

                output.Append(replacementText ?? string.Empty);
                cursor = Math.Max(cursor, span.StartIndex + span.Length);
            }

            if (cursor < sourceText.Length)
            {
                output.Append(sourceText, cursor, sourceText.Length - cursor);
            }

            return output.ToString();
        }

        private static string NormalizeSearchText(
            string text,
            bool isMatchCase,
            bool isAccentInsensitive,
            out int[] sourceIndexMap)
        {
            if (string.IsNullOrEmpty(text))
            {
                sourceIndexMap = Array.Empty<int>();
                return string.Empty;
            }

            var normalizedBuilder = new StringBuilder();
            var indexMap = new List<int>();

            for (var sourceIndex = 0; sourceIndex < text.Length; sourceIndex++)
            {
                var characterText = NormalizeCharacter(
                    text[sourceIndex],
                    isMatchCase,
                    isAccentInsensitive);

                for (var index = 0; index < characterText.Length; index++)
                {
                    normalizedBuilder.Append(characterText[index]);
                    indexMap.Add(sourceIndex);
                }
            }

            sourceIndexMap = indexMap.ToArray();
            return normalizedBuilder.ToString();
        }

        private static string NormalizeCharacter(
            char character,
            bool isMatchCase,
            bool isAccentInsensitive)
        {
            if (isAccentInsensitive && character == '\u0111')
            {
                return isMatchCase ? "d" : "D";
            }

            if (isAccentInsensitive && character == '\u0110')
            {
                return "D";
            }

            var text = character.ToString();
            if (isAccentInsensitive)
            {
                if (character == 'đ')
                {
                    text = "d";
                }
                else if (character == 'Đ')
                {
                    text = "D";
                }
                else
                {
                    var decomposed = text.Normalize(NormalizationForm.FormD);
                    var strippedBuilder = new StringBuilder();
                    foreach (var decomposedChar in decomposed)
                    {
                        if (CharUnicodeInfo.GetUnicodeCategory(decomposedChar) != UnicodeCategory.NonSpacingMark)
                        {
                            strippedBuilder.Append(decomposedChar);
                        }
                    }

                    text = strippedBuilder.ToString().Normalize(NormalizationForm.FormC);
                }
            }

            return isMatchCase ? text : text.ToUpperInvariant();
        }

        private readonly struct SearchTextSpan
        {
            public SearchTextSpan(int startIndex, int length)
            {
                StartIndex = startIndex;
                Length = length;
            }

            public int StartIndex { get; }

            public int Length { get; }
        }

        private void OnWorkbookOpen(Excel.Workbook workbook) => QueueRefresh();

        private void OnNewWorkbook(Excel.Workbook workbook) => QueueRefresh();

        private void OnWorkbookBeforeClose(Excel.Workbook workbook, ref bool cancel) => QueueRefresh();

        private void OnWorkbookActivate(Excel.Workbook workbook) => QueueRefresh();

        private void OnWorkbookAfterSave(Excel.Workbook workbook, bool success) => QueueRefresh();

        private void OnSheetActivate(object sheet) => QueueRefresh();

        private void OnSheetDeactivate(object sheet) => QueueRefresh();

        private void OnWorkbookNewSheet(Excel.Workbook workbook, object sheet) => QueueRefresh();

        private void OnWindowActivate(Excel.Workbook workbook, Excel.Window window) => QueueRefresh();
    }
}

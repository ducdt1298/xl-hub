using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using XlHub.Models;

namespace XlHub.Services
{
    internal sealed class ExcelSearchService
    {
        private const string PersonalWorkbookName = "PERSONAL.XLSB";
        private const int SearchMaxCellsPerBlock = 4096;

        private readonly Excel.Application _application;
        private readonly object _syncRoot = new object();

        private SearchSession _currentSearchSession;
        private PendingSearchActivation _pendingKeyboardActivation;
        private int _nextSearchRequestId = 1;
        private bool _isReplaceAllRunning;

        public ExcelSearchService(Excel.Application application)
        {
            _application = application ?? throw new ArgumentNullException(nameof(application));
        }

        public int SearchCells(SearchMatchOptions options, Action<SearchExecutionUpdate> onUpdate)
        {
            if (onUpdate == null)
            {
                throw new ArgumentNullException(nameof(onUpdate));
            }

            var requestId = 0;

            lock (_syncRoot)
            {
                requestId = _nextSearchRequestId++;

                if (_isReplaceAllRunning)
                {
                    PublishSearchUpdate(
                        onUpdate,
                        new SearchExecutionUpdate(
                            requestId,
                            SearchExecutionPhase.Failed,
                            Array.Empty<SearchResultItem>(),
                            0,
                            "Replace All is currently running."));
                    return requestId;
                }

                _currentSearchSession?.RequestCancel();
                _currentSearchSession = new SearchSession(
                    requestId,
                    CloneOptions(options),
                    onUpdate);
            }

            ExcelAsyncUtil.QueueAsMacro(() => StartSearchSession(requestId));
            return requestId;
        }

        public void CancelSearch(int requestId)
        {
            lock (_syncRoot)
            {
                if (_currentSearchSession != null &&
                    _currentSearchSession.RequestId == requestId)
                {
                    _currentSearchSession.RequestCancel();
                    ExcelInteropTrace.TraceDebug($"Search request #{requestId} was marked for cancellation.");
                }
            }
        }

        public void ActivateSearchResult(
            SearchResultItem result,
            SearchActivationRequest request = null,
            Action<SearchActivationCompletion> onCompleted = null)
        {
            if (result == null ||
                string.IsNullOrWhiteSpace(result.WorkbookName) ||
                string.IsNullOrWhiteSpace(result.SheetName) ||
                string.IsNullOrWhiteSpace(result.CellAddress))
            {
                PublishSearchActivationCompletion(
                    onCompleted,
                    request,
                    SearchActivationStatus.Failed,
                    new InvalidOperationException("Search result is no longer available."));
                return;
            }

            var activationRequest = request ?? new SearchActivationRequest(0, SearchActivationSource.Programmatic);
            var activation = new PendingSearchActivation(
                activationRequest,
                result.WorkbookName,
                result.SheetName,
                result.CellAddress,
                onCompleted);

            if (activationRequest.AllowsCoalescing)
            {
                lock (_syncRoot)
                {
                    _pendingKeyboardActivation = activation;
                }

                ExcelAsyncUtil.QueueAsMacro(
                    () => ProcessPendingKeyboardActivation(activationRequest.ActivationId));
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() => ExecuteSearchActivation(activation));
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

            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            Excel.Range cell = null;
            try
            {
                workbook = FindWorkbook(result.WorkbookName);
                worksheet = FindWorksheet(workbook, result.SheetName);
                cell = worksheet?.Range[result.CellAddress] as Excel.Range;
                ReplaceCellText(
                    cell,
                    PrepareSearchOptions(CloneOptions(options)),
                    replacementText);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReplaceMatch), exception);
            }
            finally
            {
                TryReleaseComObject(cell);
                TryReleaseComObject(worksheet);
                TryReleaseComObject(workbook);
            }
        }

        public void ReplaceAllMatches(
            SearchMatchOptions options,
            string replacementText,
            Action<ReplaceAllExecutionUpdate> onUpdate)
        {
            if (onUpdate == null)
            {
                throw new ArgumentNullException(nameof(onUpdate));
            }

            lock (_syncRoot)
            {
                if (_isReplaceAllRunning)
                {
                    PublishReplaceAllUpdate(
                        onUpdate,
                        new ReplaceAllExecutionUpdate(
                            ReplaceAllExecutionPhase.Failed,
                            0,
                            "Replace All is already running."));
                    return;
                }

                _isReplaceAllRunning = true;
                _currentSearchSession?.RequestCancel();
                _currentSearchSession = null;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
                StartReplaceAllOperation(CloneOptions(options), replacementText ?? string.Empty, onUpdate));
        }

        private void StartSearchSession(int requestId)
        {
            var session = GetCurrentSearchSession(requestId);
            if (session == null)
            {
                return;
            }

            try
            {
                session.Initialize(
                    BuildSearchPlan(session.Options),
                    PrepareSearchOptions(session.Options));
                if (!IsCurrentSearchSession(session))
                {
                    return;
                }

                PublishSearchUpdate(
                    session.OnUpdate,
                    new SearchExecutionUpdate(
                        session.RequestId,
                        SearchExecutionPhase.Started,
                        Array.Empty<SearchResultItem>(),
                        0,
                        BuildSearchStatusText(session)));

                if (session.WorksheetPlans.Count == 0)
                {
                    CompleteSearchSession(session, SearchExecutionPhase.Completed, "0 results.");
                    return;
                }

                QueueNextSearchBlock(session.RequestId);
            }
            catch (Exception exception)
            {
                if (IsCurrentSearchSession(session))
                {
                    FailSearchSession(session, exception, "Search failed to start.");
                }
            }
        }

        private void ProcessSearchBlock(int requestId)
        {
            var session = GetCurrentSearchSession(requestId);
            if (session == null)
            {
                return;
            }

            if (session.IsCancellationRequested)
            {
                CancelSearchSession(session);
                return;
            }

            try
            {
                if (session.CurrentSheetIndex >= session.WorksheetPlans.Count)
                {
                    CompleteSearchSession(session, SearchExecutionPhase.Completed, BuildSearchCompletedText(session));
                    return;
                }

                var plan = session.WorksheetPlans[session.CurrentSheetIndex];
                if (session.NextRowOffset >= plan.RowCount)
                {
                    session.MoveToNextSheet();
                    QueueNextSearchBlock(session.RequestId);
                    return;
                }

                var workbook = FindWorkbook(plan.WorkbookName);
                var worksheet = FindWorksheet(workbook, plan.WorksheetName);
                if (worksheet == null)
                {
                    FailSearchSession(session, null, "Search source workbook or sheet is no longer available.");
                    return;
                }

                var rowsInBlock = CalculateRowsPerBlock(
                    plan.RowCount - session.NextRowOffset,
                    plan.ColumnCount);
                var firstRow = plan.FirstRow + session.NextRowOffset;
                var lastRow = firstRow + rowsInBlock - 1;
                var lastColumn = plan.FirstColumn + plan.ColumnCount - 1;

                var blockWatch = Stopwatch.StartNew();
                var firstCell = worksheet.Cells[firstRow, plan.FirstColumn] as Excel.Range;
                var lastCell = worksheet.Cells[lastRow, lastColumn] as Excel.Range;
                var blockRange = worksheet.Range[firstCell, lastCell];
                var blockValues = blockRange.Value2;
                var blockResults = ScanSearchBlock(
                    plan,
                    session.PreparedOptions,
                    blockValues,
                    firstRow,
                    rowsInBlock,
                    plan.ColumnCount);
                blockWatch.Stop();

                TryReleaseComObject(blockRange);
                TryReleaseComObject(lastCell);
                TryReleaseComObject(firstCell);
                TryReleaseComObject(worksheet);
                TryReleaseComObject(workbook);

                if (!IsCurrentSearchSession(session))
                {
                    return;
                }

                if (session.IsCancellationRequested)
                {
                    CancelSearchSession(session);
                    return;
                }

                session.TotalResults += blockResults.Count;
                session.BlocksProcessed++;
                session.NextRowOffset += rowsInBlock;

                ExcelInteropTrace.TraceDebug(
                    $"Search request #{session.RequestId}: sheet={plan.WorksheetName}, " +
                    $"block={session.BlocksProcessed}, rows={rowsInBlock}, " +
                    $"results={blockResults.Count}, total={session.TotalResults}, " +
                    $"elapsedMs={blockWatch.ElapsedMilliseconds}.");

                PublishSearchUpdate(
                    session.OnUpdate,
                    new SearchExecutionUpdate(
                        session.RequestId,
                        SearchExecutionPhase.Batch,
                        blockResults,
                        session.TotalResults,
                        BuildSearchStatusText(session)));

                if (IsCurrentSearchSession(session))
                {
                    QueueNextSearchBlock(session.RequestId);
                }
            }
            catch (Exception exception)
            {
                if (IsCurrentSearchSession(session))
                {
                    FailSearchSession(session, exception, "Search failed while scanning the workbook.");
                }
            }
        }

        private void StartReplaceAllOperation(
            SearchMatchOptions options,
            string replacementText,
            Action<ReplaceAllExecutionUpdate> onUpdate)
        {
            var operation = new ReplaceAllOperation(
                CloneOptions(options),
                replacementText ?? string.Empty,
                onUpdate);

            try
            {
                operation.Initialize(
                    BuildSearchPlan(operation.Options),
                    PrepareSearchOptions(operation.Options));
                PublishReplaceAllUpdate(
                    operation.OnUpdate,
                    new ReplaceAllExecutionUpdate(
                        ReplaceAllExecutionPhase.Started,
                        0,
                        BuildReplaceAllStatusText(operation)));

                if (operation.WorksheetPlans.Count == 0)
                {
                    CompleteReplaceAll(
                        operation,
                        ReplaceAllExecutionPhase.Completed,
                        "Replace All completed. 0 cells updated.");
                    return;
                }

                QueueNextReplaceAllBlock(operation);
            }
            catch (Exception exception)
            {
                FailReplaceAll(operation, exception, "Replace All failed to start.");
            }
        }

        private void ProcessReplaceAllBlock(ReplaceAllOperation operation)
        {
            try
            {
                if (operation.CurrentSheetIndex >= operation.WorksheetPlans.Count)
                {
                    CompleteReplaceAll(
                        operation,
                        ReplaceAllExecutionPhase.Completed,
                        $"Replace All completed. {operation.UpdatedCellCount} cells updated.");
                    return;
                }

                var plan = operation.WorksheetPlans[operation.CurrentSheetIndex];
                if (operation.NextRowOffset >= plan.RowCount)
                {
                    operation.MoveToNextSheet();
                    QueueNextReplaceAllBlock(operation);
                    return;
                }

                var workbook = FindWorkbook(plan.WorkbookName);
                var worksheet = FindWorksheet(workbook, plan.WorksheetName);
                if (worksheet == null)
                {
                    FailReplaceAll(operation, null, "Replace All source workbook or sheet is no longer available.");
                    return;
                }

                var rowsInBlock = CalculateRowsPerBlock(
                    plan.RowCount - operation.NextRowOffset,
                    plan.ColumnCount);
                var firstRow = plan.FirstRow + operation.NextRowOffset;
                var lastRow = firstRow + rowsInBlock - 1;
                var lastColumn = plan.FirstColumn + plan.ColumnCount - 1;

                var blockWatch = Stopwatch.StartNew();
                var firstCell = worksheet.Cells[firstRow, plan.FirstColumn] as Excel.Range;
                var lastCell = worksheet.Cells[lastRow, lastColumn] as Excel.Range;
                var blockRange = worksheet.Range[firstCell, lastCell];
                var blockValues = blockRange.Value2;
                var updatedInBlock = ReplaceAllInBlock(
                    worksheet,
                    operation.PreparedOptions,
                    operation.ReplacementText,
                    blockValues,
                    firstRow,
                    rowsInBlock,
                    plan.FirstColumn,
                    plan.ColumnCount);
                blockWatch.Stop();

                TryReleaseComObject(blockRange);
                TryReleaseComObject(lastCell);
                TryReleaseComObject(firstCell);
                TryReleaseComObject(worksheet);
                TryReleaseComObject(workbook);

                operation.UpdatedCellCount += updatedInBlock;
                operation.BlocksProcessed++;
                operation.NextRowOffset += rowsInBlock;

                ExcelInteropTrace.TraceDebug(
                    $"Replace All: sheet={plan.WorksheetName}, block={operation.BlocksProcessed}, " +
                    $"rows={rowsInBlock}, updated={updatedInBlock}, total={operation.UpdatedCellCount}, " +
                    $"elapsedMs={blockWatch.ElapsedMilliseconds}.");

                PublishReplaceAllUpdate(
                    operation.OnUpdate,
                    new ReplaceAllExecutionUpdate(
                        ReplaceAllExecutionPhase.Progress,
                        operation.UpdatedCellCount,
                        BuildReplaceAllStatusText(operation)));

                QueueNextReplaceAllBlock(operation);
            }
            catch (Exception exception)
            {
                FailReplaceAll(operation, exception, "Replace All failed while scanning the workbook.");
            }
        }

        private void QueueNextSearchBlock(int requestId)
        {
            ExcelAsyncUtil.QueueAsMacro(() => ProcessSearchBlock(requestId));
        }

        private void ProcessPendingKeyboardActivation(int activationId)
        {
            PendingSearchActivation activation;
            lock (_syncRoot)
            {
                if (_pendingKeyboardActivation == null ||
                    _pendingKeyboardActivation.Request.ActivationId != activationId)
                {
                    return;
                }

                activation = _pendingKeyboardActivation;
                _pendingKeyboardActivation = null;
            }

            ExecuteSearchActivation(activation);
        }

        private void ExecuteSearchActivation(PendingSearchActivation activation)
        {
            if (activation == null)
            {
                return;
            }

            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            Excel.Range cell = null;
            try
            {
                workbook = FindWorkbook(activation.WorkbookName);
                workbook?.Activate();

                worksheet = FindWorksheet(workbook, activation.SheetName);
                worksheet?.Activate();

                cell = worksheet?.Range[activation.CellAddress] as Excel.Range;
                cell?.Activate();

                PublishSearchActivationCompletion(
                    activation.OnCompleted,
                    activation.Request,
                    cell == null ? SearchActivationStatus.Failed : SearchActivationStatus.Applied,
                    cell == null
                        ? new InvalidOperationException("Search result cell is no longer available.")
                        : null);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ExecuteSearchActivation), exception);
                PublishSearchActivationCompletion(
                    activation.OnCompleted,
                    activation.Request,
                    SearchActivationStatus.Failed,
                    exception);
            }
            finally
            {
                TryReleaseComObject(cell);
                TryReleaseComObject(worksheet);
                TryReleaseComObject(workbook);
            }
        }

        private void QueueNextReplaceAllBlock(ReplaceAllOperation operation)
        {
            ExcelAsyncUtil.QueueAsMacro(() => ProcessReplaceAllBlock(operation));
        }

        private IReadOnlyList<WorksheetScanPlan> BuildSearchPlan(SearchMatchOptions options)
        {
            var plans = new List<WorksheetScanPlan>();
            Excel.Workbook workbook = null;
            Excel.Sheets sheets = null;
            object activeSheet = null;
            try
            {
                workbook = _application?.ActiveWorkbook;
                if (workbook == null ||
                    workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                {
                    return plans;
                }

                var workbookName = workbook.Name;
                if (options?.Scope == SearchScope.Sheet)
                {
                    activeSheet = _application?.ActiveSheet;
                    if (activeSheet is Excel.Worksheet activeWorksheet)
                    {
                        var plan = BuildWorksheetScanPlan(workbookName, activeWorksheet);
                        if (plan != null)
                        {
                            plans.Add(plan);
                        }
                    }

                    return plans;
                }

                sheets = workbook.Sheets;
                var count = sheets.Count;
                for (var index = 1; index <= count; index++)
                {
                    object sheetObject = null;
                    try
                    {
                        sheetObject = sheets[index];
                        if (sheetObject is Excel.Worksheet worksheet)
                        {
                            var plan = BuildWorksheetScanPlan(workbookName, worksheet);
                            if (plan != null)
                            {
                                plans.Add(plan);
                            }
                        }
                    }
                    finally
                    {
                        TryReleaseComObject(sheetObject);
                    }
                }

                return plans;
            }
            finally
            {
                TryReleaseComObject(sheets);
                TryReleaseComObject(activeSheet);
                TryReleaseComObject(workbook);
            }
        }

        private static WorksheetScanPlan BuildWorksheetScanPlan(string workbookName, Excel.Worksheet worksheet)
        {
            if (worksheet == null)
            {
                return null;
            }

            Excel.Range usedRange = null;
            Excel.Range rows = null;
            Excel.Range columns = null;
            try
            {
                usedRange = worksheet.UsedRange;
                if (usedRange == null)
                {
                    return null;
                }

                rows = usedRange.Rows;
                columns = usedRange.Columns;
                return new WorksheetScanPlan(
                    workbookName,
                    worksheet.Name,
                    usedRange.Row,
                    usedRange.Column,
                    rows.Count,
                    columns.Count);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(BuildWorksheetScanPlan), exception);
                return null;
            }
            finally
            {
                TryReleaseComObject(columns);
                TryReleaseComObject(rows);
                TryReleaseComObject(usedRange);
            }
        }

        private List<SearchResultItem> ScanSearchBlock(
            WorksheetScanPlan plan,
            PreparedSearchOptions preparedOptions,
            object blockValues,
            int firstRow,
            int rowCount,
            int columnCount)
        {
            var results = new List<SearchResultItem>();

            for (var rowOffset = 0; rowOffset < rowCount; rowOffset++)
            {
                var absoluteRow = firstRow + rowOffset;
                for (var columnOffset = 0; columnOffset < columnCount; columnOffset++)
                {
                    var rawValue = GetBlockValue(blockValues, rowOffset + 1, columnOffset + 1);
                    if (rawValue == null)
                    {
                        continue;
                    }

                    var absoluteColumn = plan.FirstColumn + columnOffset;
                    var cellText = GetCellSearchText(rawValue);
                    if (string.IsNullOrEmpty(cellText))
                    {
                        continue;
                    }

                    var spans = FindMatchSpans(cellText, preparedOptions);
                    if (spans.Count == 0)
                    {
                        continue;
                    }

                    results.Add(new SearchResultItem
                    {
                        WorkbookName = plan.WorkbookName,
                        SheetName = plan.WorksheetName,
                        CellAddress = BuildCellAddress(absoluteRow, absoluteColumn),
                        RowNumber = absoluteRow,
                        ValueText = cellText,
                        MatchSpans = spans
                    });
                }
            }

            return results;
        }

        private int ReplaceAllInBlock(
            Excel.Worksheet worksheet,
            PreparedSearchOptions preparedOptions,
            string replacementText,
            object blockValues,
            int firstRow,
            int rowCount,
            int firstColumn,
            int columnCount)
        {
            var updatedCells = 0;

            for (var rowOffset = 0; rowOffset < rowCount; rowOffset++)
            {
                var absoluteRow = firstRow + rowOffset;
                for (var columnOffset = 0; columnOffset < columnCount; columnOffset++)
                {
                    var rawValue = GetBlockValue(blockValues, rowOffset + 1, columnOffset + 1);
                    if (rawValue == null)
                    {
                        continue;
                    }

                    var absoluteColumn = firstColumn + columnOffset;
                    var sourceText = GetCellSearchText(rawValue);
                    string updatedText;
                    if (!TryBuildReplacementText(
                            sourceText,
                            preparedOptions,
                            replacementText,
                            out updatedText))
                    {
                        continue;
                    }

                    Excel.Range cell = null;
                    try
                    {
                        cell = worksheet.Cells[absoluteRow, absoluteColumn] as Excel.Range;
                        if (cell == null)
                        {
                            continue;
                        }

                        cell.Value2 = updatedText;
                        updatedCells++;
                    }
                    catch (Exception exception)
                    {
                        ExcelInteropTrace.TraceComError(nameof(ReplaceAllInBlock), exception);
                    }
                    finally
                    {
                        TryReleaseComObject(cell);
                    }
                }
            }

            return updatedCells;
        }

        private bool ReplaceCellText(
            Excel.Range cell,
            PreparedSearchOptions preparedOptions,
            string replacementText)
        {
            if (cell == null ||
                preparedOptions == null ||
                !preparedOptions.HasQuery)
            {
                return false;
            }

            try
            {
                var rawValue = cell.Value2;
                if (rawValue == null)
                {
                    return false;
                }

                var sourceText = GetCellSearchText(rawValue);
                string updatedText;
                if (!TryBuildReplacementText(
                        sourceText,
                        preparedOptions,
                        replacementText,
                        out updatedText))
                {
                    return false;
                }

                cell.Value2 = updatedText;
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReplaceCellText), exception);
                return false;
            }
        }

        private static bool TryBuildReplacementText(
            string sourceText,
            PreparedSearchOptions preparedOptions,
            string replacementText,
            out string updatedText)
        {
            updatedText = sourceText ?? string.Empty;
            if (string.IsNullOrEmpty(sourceText))
            {
                return false;
            }

            var spans = FindMatchSpans(sourceText, preparedOptions);
            if (spans.Count == 0)
            {
                return false;
            }

            updatedText = ReplaceBySpans(sourceText, spans, replacementText ?? string.Empty);
            return !string.Equals(sourceText, updatedText, StringComparison.Ordinal);
        }

        private SearchSession GetCurrentSearchSession(int requestId)
        {
            lock (_syncRoot)
            {
                if (_currentSearchSession == null ||
                    _currentSearchSession.RequestId != requestId)
                {
                    return null;
                }

                return _currentSearchSession;
            }
        }

        private bool IsCurrentSearchSession(SearchSession session)
        {
            if (session == null)
            {
                return false;
            }

            lock (_syncRoot)
            {
                return ReferenceEquals(_currentSearchSession, session);
            }
        }

        private void CompleteSearchSession(SearchSession session, SearchExecutionPhase phase, string statusText)
        {
            if (!ClearCurrentSearchSession(session.RequestId))
            {
                return;
            }

            PublishSearchUpdate(
                session.OnUpdate,
                new SearchExecutionUpdate(
                    session.RequestId,
                    phase,
                    Array.Empty<SearchResultItem>(),
                    session.TotalResults,
                    statusText));
        }

        private void CancelSearchSession(SearchSession session)
        {
            if (!ClearCurrentSearchSession(session.RequestId))
            {
                return;
            }

            ExcelInteropTrace.TraceDebug(
                $"Search request #{session.RequestId} canceled after {session.BlocksProcessed} blocks and {session.TotalResults} results.");

            PublishSearchUpdate(
                session.OnUpdate,
                new SearchExecutionUpdate(
                    session.RequestId,
                    SearchExecutionPhase.Canceled,
                    Array.Empty<SearchResultItem>(),
                    session.TotalResults,
                    $"Search canceled. {session.TotalResults} results were found before cancellation."));
        }

        private void FailSearchSession(SearchSession session, Exception exception, string statusText)
        {
            if (!ClearCurrentSearchSession(session.RequestId))
            {
                return;
            }

            ExcelInteropTrace.TraceComError(
                nameof(FailSearchSession),
                exception ?? new InvalidOperationException(statusText));

            PublishSearchUpdate(
                session.OnUpdate,
                new SearchExecutionUpdate(
                    session.RequestId,
                    SearchExecutionPhase.Failed,
                    Array.Empty<SearchResultItem>(),
                    session.TotalResults,
                    statusText,
                    exception));
        }

        private bool ClearCurrentSearchSession(int requestId)
        {
            lock (_syncRoot)
            {
                if (_currentSearchSession != null &&
                    _currentSearchSession.RequestId == requestId)
                {
                    _currentSearchSession = null;
                    return true;
                }

                return false;
            }
        }

        private void CompleteReplaceAll(
            ReplaceAllOperation operation,
            ReplaceAllExecutionPhase phase,
            string statusText)
        {
            EndReplaceAll();
            PublishReplaceAllUpdate(
                operation.OnUpdate,
                new ReplaceAllExecutionUpdate(
                    phase,
                    operation.UpdatedCellCount,
                    statusText));
        }

        private void FailReplaceAll(
            ReplaceAllOperation operation,
            Exception exception,
            string statusText)
        {
            EndReplaceAll();
            ExcelInteropTrace.TraceComError(
                nameof(FailReplaceAll),
                exception ?? new InvalidOperationException(statusText));
            PublishReplaceAllUpdate(
                operation.OnUpdate,
                new ReplaceAllExecutionUpdate(
                    ReplaceAllExecutionPhase.Failed,
                    operation.UpdatedCellCount,
                    statusText,
                    exception));
        }

        private void EndReplaceAll()
        {
            lock (_syncRoot)
            {
                _isReplaceAllRunning = false;
            }
        }

        private Excel.Workbook FindWorkbook(string workbookName)
        {
            Excel.Workbooks workbooks = null;
            try
            {
                workbooks = _application?.Workbooks;
                if (workbooks == null)
                {
                    return null;
                }

                var count = workbooks.Count;
                for (var i = 1; i <= count; i++)
                {
                    var workbook = workbooks[i];
                    if (workbook != null &&
                        workbook.Name.Equals(workbookName, StringComparison.OrdinalIgnoreCase))
                    {
                        return workbook;
                    }

                    TryReleaseComObject(workbook);
                }

                return null;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(FindWorkbook), exception);
                return null;
            }
            finally
            {
                TryReleaseComObject(workbooks);
            }
        }

        private Excel.Worksheet FindWorksheet(Excel.Workbook workbook, string sheetName)
        {
            if (workbook == null || string.IsNullOrWhiteSpace(sheetName))
            {
                return null;
            }

            Excel.Sheets sheets = null;
            try
            {
                sheets = workbook.Sheets;
                var count = sheets.Count;
                for (var index = 1; index <= count; index++)
                {
                    object sheetObject = null;
                    try
                    {
                        sheetObject = sheets[index];
                        if (sheetObject is Excel.Worksheet worksheet &&
                            sheetName.Equals(worksheet.Name, StringComparison.OrdinalIgnoreCase))
                        {
                            sheetObject = null; // ownership transferred to caller; do not release
                            return worksheet;
                        }
                    }
                    catch (Exception exception)
                    {
                        ExcelInteropTrace.TraceComError(nameof(FindWorksheet), exception);
                    }
                    finally
                    {
                        TryReleaseComObject(sheetObject);
                    }
                }

                return null;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(FindWorksheet), exception);
                return null;
            }
            finally
            {
                TryReleaseComObject(sheets);
            }
        }

        private static SearchMatchOptions CloneOptions(SearchMatchOptions options)
        {
            if (options == null)
            {
                return new SearchMatchOptions();
            }

            return new SearchMatchOptions
            {
                Query = options.Query ?? string.Empty,
                IsMatchCase = options.IsMatchCase,
                IsAccentInsensitive = options.IsAccentInsensitive,
                Scope = options.Scope
            };
        }

        private static void PublishSearchActivationCompletion(
            Action<SearchActivationCompletion> onCompleted,
            SearchActivationRequest request,
            SearchActivationStatus status,
            Exception error = null)
        {
            if (onCompleted == null)
            {
                return;
            }

            try
            {
                onCompleted(
                    new SearchActivationCompletion(
                        request?.ActivationId ?? 0,
                        request?.Source ?? SearchActivationSource.Programmatic,
                        status,
                        error));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishSearchActivationCompletion), exception);
            }
        }

        private static void PublishSearchUpdate(Action<SearchExecutionUpdate> onUpdate, SearchExecutionUpdate update)
        {
            try
            {
                onUpdate?.Invoke(update);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishSearchUpdate), exception);
            }
        }

        private static void PublishReplaceAllUpdate(Action<ReplaceAllExecutionUpdate> onUpdate, ReplaceAllExecutionUpdate update)
        {
            try
            {
                onUpdate?.Invoke(update);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishReplaceAllUpdate), exception);
            }
        }

        private static void TryReleaseComObject(object value)
        {
            if (value == null || !Marshal.IsComObject(value))
            {
                return;
            }

            try
            {
                Marshal.ReleaseComObject(value);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryReleaseComObject), exception);
            }
        }

        private static object GetBlockValue(object blockValues, int rowIndex, int columnIndex)
        {
            if (blockValues == null)
            {
                return null;
            }

            if (blockValues is object[,] matrix)
            {
                return matrix[rowIndex, columnIndex];
            }

            return rowIndex == 1 && columnIndex == 1
                ? blockValues
                : null;
        }

        private static int CalculateRowsPerBlock(int remainingRows, int columnCount)
        {
            if (remainingRows <= 0)
            {
                return 0;
            }

            var safeColumnCount = Math.Max(1, columnCount);
            var rowsPerBlock = Math.Max(1, SearchMaxCellsPerBlock / safeColumnCount);
            return Math.Min(remainingRows, rowsPerBlock);
        }

        private static string GetCellSearchText(object rawValue)
        {
            if (rawValue == null)
            {
                return string.Empty;
            }

            if (rawValue is string textValue)
            {
                return textValue;
            }

            return Convert.ToString(rawValue, CultureInfo.CurrentCulture) ?? string.Empty;
        }

        private static string BuildCellAddress(int rowNumber, int columnNumber)
        {
            return $"{BuildColumnName(columnNumber)}{rowNumber.ToString(CultureInfo.InvariantCulture)}";
        }

        private static string BuildColumnName(int columnNumber)
        {
            if (columnNumber <= 0)
            {
                return string.Empty;
            }

            var builder = new StringBuilder();
            var current = columnNumber;
            while (current > 0)
            {
                current--;
                builder.Insert(0, (char)('A' + (current % 26)));
                current /= 26;
            }

            return builder.ToString();
        }

        private static IReadOnlyList<SearchTextSpan> FindMatchSpans(
            string sourceText,
            PreparedSearchOptions preparedOptions)
        {
            var spans = new List<SearchTextSpan>();
            if (string.IsNullOrEmpty(sourceText) ||
                preparedOptions == null ||
                !preparedOptions.HasQuery)
            {
                return spans;
            }

            var normalizedSource = NormalizeSearchText(
                sourceText,
                preparedOptions.IsMatchCase,
                preparedOptions.IsAccentInsensitive,
                out var sourceIndexMap);
            var normalizedQuery = preparedOptions.NormalizedQuery;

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
            foreach (var span in spans)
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
                var normalizedCharacter = NormalizeCharacter(
                    text[sourceIndex],
                    isMatchCase,
                    isAccentInsensitive);

                normalizedBuilder.Append(normalizedCharacter);
                for (var i = 0; i < normalizedCharacter.Length; i++)
                {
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
            string text;
            if (isAccentInsensitive && character == '\u0111')
            {
                text = "d";
            }
            else if (isAccentInsensitive && character == '\u0110')
            {
                text = "D";
            }
            else
            {
                text = character.ToString();
                if (isAccentInsensitive)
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

        private static string BuildSearchStatusText(SearchSession session)
        {
            if (session.WorksheetPlans.Count == 0)
            {
                return "Searching...";
            }

            var currentSheetIndex = Math.Min(session.CurrentSheetIndex, session.WorksheetPlans.Count - 1);
            var currentSheetName = session.WorksheetPlans[currentSheetIndex].WorksheetName;
            return $"Searching {currentSheetName} ({currentSheetIndex + 1}/{session.WorksheetPlans.Count}), {session.TotalResults} results found.";
        }

        private static string BuildSearchCompletedText(SearchSession session)
        {
            if (session.Options.Scope == SearchScope.Workbook)
            {
                return $"{session.TotalResults} results in {session.WorksheetPlans.Count} sheets.";
            }

            return $"{session.TotalResults} results.";
        }

        private static string BuildReplaceAllStatusText(ReplaceAllOperation operation)
        {
            if (operation.WorksheetPlans.Count == 0)
            {
                return "Replacing...";
            }

            var currentSheetIndex = Math.Min(operation.CurrentSheetIndex, operation.WorksheetPlans.Count - 1);
            var currentSheetName = operation.WorksheetPlans[currentSheetIndex].WorksheetName;
            return $"Replacing in {currentSheetName} ({currentSheetIndex + 1}/{operation.WorksheetPlans.Count}), {operation.UpdatedCellCount} cells updated.";
        }

        private static PreparedSearchOptions PrepareSearchOptions(SearchMatchOptions options)
        {
            options ??= new SearchMatchOptions();
            var normalizedQuery = NormalizeSearchText(
                options.Query ?? string.Empty,
                options.IsMatchCase,
                options.IsAccentInsensitive,
                out _);

            return new PreparedSearchOptions(
                options.IsMatchCase,
                options.IsAccentInsensitive,
                normalizedQuery);
        }

        private sealed class WorksheetScanPlan
        {
            public WorksheetScanPlan(
                string workbookName,
                string worksheetName,
                int firstRow,
                int firstColumn,
                int rowCount,
                int columnCount)
            {
                WorkbookName = workbookName;
                WorksheetName = worksheetName;
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                RowCount = Math.Max(0, rowCount);
                ColumnCount = Math.Max(0, columnCount);
            }

            public string WorkbookName { get; }

            public string WorksheetName { get; }

            public int FirstRow { get; }

            public int FirstColumn { get; }

            public int RowCount { get; }

            public int ColumnCount { get; }
        }

        private sealed class PreparedSearchOptions
        {
            public PreparedSearchOptions(
                bool isMatchCase,
                bool isAccentInsensitive,
                string normalizedQuery)
            {
                IsMatchCase = isMatchCase;
                IsAccentInsensitive = isAccentInsensitive;
                NormalizedQuery = normalizedQuery ?? string.Empty;
            }

            public bool IsMatchCase { get; }

            public bool IsAccentInsensitive { get; }

            public string NormalizedQuery { get; }

            public bool HasQuery => !string.IsNullOrWhiteSpace(NormalizedQuery);
        }

        private sealed class SearchSession
        {
            public SearchSession(
                int requestId,
                SearchMatchOptions options,
                Action<SearchExecutionUpdate> onUpdate)
            {
                RequestId = requestId;
                Options = options ?? new SearchMatchOptions();
                OnUpdate = onUpdate;
                WorksheetPlans = Array.Empty<WorksheetScanPlan>();
            }

            public int RequestId { get; }

            public SearchMatchOptions Options { get; }

            public Action<SearchExecutionUpdate> OnUpdate { get; }

            public IReadOnlyList<WorksheetScanPlan> WorksheetPlans { get; private set; }

            public PreparedSearchOptions PreparedOptions { get; private set; }

            public int CurrentSheetIndex { get; private set; }

            public int NextRowOffset { get; set; }

            public int TotalResults { get; set; }

            public int BlocksProcessed { get; set; }

            public bool IsCancellationRequested { get; private set; }

            public void Initialize(
                IReadOnlyList<WorksheetScanPlan> worksheetPlans,
                PreparedSearchOptions preparedOptions)
            {
                WorksheetPlans = worksheetPlans ?? Array.Empty<WorksheetScanPlan>();
                PreparedOptions = preparedOptions ?? new PreparedSearchOptions(false, true, string.Empty);
                CurrentSheetIndex = 0;
                NextRowOffset = 0;
                TotalResults = 0;
                BlocksProcessed = 0;
            }

            public void MoveToNextSheet()
            {
                CurrentSheetIndex++;
                NextRowOffset = 0;
            }

            public void RequestCancel()
            {
                IsCancellationRequested = true;
            }
        }

        private sealed class PendingSearchActivation
        {
            public PendingSearchActivation(
                SearchActivationRequest request,
                string workbookName,
                string sheetName,
                string cellAddress,
                Action<SearchActivationCompletion> onCompleted)
            {
                Request = request ?? new SearchActivationRequest(0, SearchActivationSource.Programmatic);
                WorkbookName = workbookName ?? string.Empty;
                SheetName = sheetName ?? string.Empty;
                CellAddress = cellAddress ?? string.Empty;
                OnCompleted = onCompleted;
            }

            public SearchActivationRequest Request { get; }

            public string WorkbookName { get; }

            public string SheetName { get; }

            public string CellAddress { get; }

            public Action<SearchActivationCompletion> OnCompleted { get; }
        }

        private sealed class ReplaceAllOperation
        {
            public ReplaceAllOperation(
                SearchMatchOptions options,
                string replacementText,
                Action<ReplaceAllExecutionUpdate> onUpdate)
            {
                Options = options ?? new SearchMatchOptions();
                ReplacementText = replacementText ?? string.Empty;
                OnUpdate = onUpdate;
                WorksheetPlans = Array.Empty<WorksheetScanPlan>();
            }

            public SearchMatchOptions Options { get; }

            public string ReplacementText { get; }

            public Action<ReplaceAllExecutionUpdate> OnUpdate { get; }

            public IReadOnlyList<WorksheetScanPlan> WorksheetPlans { get; private set; }

            public PreparedSearchOptions PreparedOptions { get; private set; }

            public int CurrentSheetIndex { get; private set; }

            public int NextRowOffset { get; set; }

            public int UpdatedCellCount { get; set; }

            public int BlocksProcessed { get; set; }

            public void Initialize(
                IReadOnlyList<WorksheetScanPlan> worksheetPlans,
                PreparedSearchOptions preparedOptions)
            {
                WorksheetPlans = worksheetPlans ?? Array.Empty<WorksheetScanPlan>();
                PreparedOptions = preparedOptions ?? new PreparedSearchOptions(false, true, string.Empty);
                CurrentSheetIndex = 0;
                NextRowOffset = 0;
                UpdatedCellCount = 0;
                BlocksProcessed = 0;
            }

            public void MoveToNextSheet()
            {
                CurrentSheetIndex++;
                NextRowOffset = 0;
            }
        }
    }
}

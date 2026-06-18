using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Interop;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using XlHub.Models;
using XlHub.UI;

namespace XlHub.Services
{
    internal sealed class ExcelInteropService : IDisposable
    {
        private const int NativeSheetMetadataWatcherIntervalMilliseconds = 750;
        private const int ShowWindowRestore = 9;
        private const string PersonalWorkbookName = "PERSONAL.XLSB";
        private const int MsoAutoSizeNone = 0;
        private const int MsoShapeTypeGroup = 6;
        private const int MsoShapeTypePicture = 13;
        private const int MsoShapeTypeLinkedPicture = 11;
        private const int MinimapImageArgb = unchecked((int)0xFF8B5CF6);
        private const int MsoTriStateFalse = 0;
        private const int MsoTriStateTrue = -1;
        private const double ShapeTextOverflowTolerancePoints = 0.5d;
        private const double ShapeTextFitPaddingPoints = 2d;
        private const double ShapeTextResizeTolerancePoints = 0.1d;
        private const int MinimapMaxUsedRows = 200_000;
        private const int MinimapMaxUsedColumns = 16_384;
        private const int MinimapMaxAreas = 20_000;
        private const int MinimapMaxShapes = 2_000;
        private const int MinimapMaxColorReads = 3_000;
        private const int MinimapMaxColorReadsPerSlice = 400;
        private const int MinimapMaxShapesPerSlice = 60;
        private const int VersionHighlightYellowOle = 0x00FFFF;
        private const int VersionHighlightCellsPerBlock = 65_536;

        private readonly Excel.Application _application;
        private readonly Excel.AppEvents_Event _applicationEvents;
        private readonly ExcelCatalogSnapshotService _catalogService;
        private readonly ExcelSearchService _searchService;
        private readonly WorkbookShortcutHookService _workbookShortcutHookService;
        private readonly object _invalidationSync = new object();
        private readonly object _nativeSheetMetadataSync = new object();
        private readonly object _shapeTextFitUndoSync = new object();
        private readonly object _versionHighlightUndoSync = new object();
        private readonly object _minimapSync = new object();
        private readonly PaneStateService _paneStateService;
        private readonly Timer _nativeSheetMetadataWatcher;
        private MinimapSamplingSession _currentMinimapSession;

        private CatalogInvalidation _pendingInvalidation;
        private ActiveWorkbookMetadataSignature _lastObservedActiveWorkbookMetadata;
        private IReadOnlyList<WorkbookWindowMonitorSignature> _lastObservedWorkbookWindowMonitors;
        private bool _invalidationQueued;
        private bool _nativeSheetMetadataWatchQueued;
        private bool _disposed;
        private int _invalidationBurstCount;
        private int _workbookSyncApplyDepth;
        private int _workbookSyncActivationVersion;
        private ShapeTextFitUndoState _lastShapeTextFitUndoState;
        private VersionHighlightUndoState _lastVersionHighlightUndoState;

        public ExcelInteropService(
            PaneStateService paneStateService)
        {
            _paneStateService = paneStateService ?? throw new ArgumentNullException(nameof(paneStateService));
            _application = (Excel.Application)ExcelDnaUtil.Application;
            _applicationEvents = (Excel.AppEvents_Event)_application;
            _catalogService = new ExcelCatalogSnapshotService(_application);
            _searchService = new ExcelSearchService(_application);
            _workbookShortcutHookService = new WorkbookShortcutHookService(
                next => SwitchToAdjacentWorkbook(next),
                SwitchToLinkedWorkbook,
                OpenGoToDialog,
                OpenSearchTabAndFocus,
                RunFitShapeTextCommand,
                ToggleHubPanelCommand,
                OpenNavigatorTab,
                CaptureVisualBookmarkFromShortcut);
            _nativeSheetMetadataWatcher = new Timer(OnNativeSheetMetadataWatcherTick, null, Timeout.Infinite, Timeout.Infinite);
            _lastObservedActiveWorkbookMetadata = CaptureActiveWorkbookMetadata();
            _lastObservedWorkbookWindowMonitors = CaptureWorkbookWindowMonitorSignatures();
            UpdateWorkbookShortcutHook();
            AttachEvents();
            _paneStateService.StateChanged += OnPaneStateChanged;
            UpdateNativeSheetMetadataWatcherState(
                _paneStateService.CurrentState.IsPaneVisible,
                queueImmediateCheck: false);
        }

        public event EventHandler WorkbookCatalogChanged;

        public event EventHandler SheetCatalogChanged;

        public event EventHandler ActiveWindowChanged;

        public event EventHandler VisualBookmarkCaptureRequested;

        public event EventHandler ActiveSheetDataChanged;

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        public int? GetActiveWindowHandle() => _catalogService.GetActiveWindowHandle();

        public string GetActiveWorkbookName() => _catalogService.GetActiveWorkbookName();

        public string GetActiveWorkbookKey() => _catalogService.GetActiveWorkbookKey();

        public string GetActiveWorkbookFullPath()
        {
            try
            {
                return GetWorkbookFullPathOrNull(_application?.ActiveWorkbook);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetActiveWorkbookFullPath), exception);
                return null;
            }
        }

        public string GetActiveSheetName() => _catalogService.GetActiveSheetName();

        public string GetActiveCellAddress()
        {
            try
            {
                var workbook = _application?.ActiveWorkbook;
                if (workbook == null ||
                    workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }

                if (!(_application?.ActiveCell is Excel.Range activeCell))
                {
                    return null;
                }

                dynamic activeCellDynamic = activeCell;
                return activeCellDynamic.Address[false, false, Excel.XlReferenceStyle.xlA1];
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetActiveCellAddress), exception);
                return null;
            }
        }

        public string GetGoToInitialText()
        {
            return TryGetActiveCellPosition(out var rowNumber, out var columnNumber)
                ? $"{rowNumber}:{columnNumber}"
                : string.Empty;
        }

        public IReadOnlyList<WorkbookItem> GetAllWorkbooks() => _catalogService.GetAllWorkbooks();

        public IReadOnlyList<SheetItem> GetAllSheets(bool includeHiddenSheets) =>
            _catalogService.GetAllSheets(includeHiddenSheets);

        public IReadOnlyList<SheetItem> GetSheetsForWorkbook(string workbookKey, bool includeHiddenSheets) =>
            _catalogService.GetSheetsForWorkbook(workbookKey, includeHiddenSheets);

        public IDisposable SuspendWorkbookShortcuts() =>
            _disposed ? null : _workbookShortcutHookService.Suspend();

        public void OpenGoToDialog()
        {
            if (_disposed)
            {
                return;
            }

            IDisposable shortcutScope = null;
            try
            {
                shortcutScope = SuspendWorkbookShortcuts();
                var dialog = new GoToWindow(GetGoToInitialText());
                var ownerHandle = GetActiveWindowHandle();
                if (ownerHandle.HasValue)
                {
                    new WindowInteropHelper(dialog).Owner = new IntPtr(ownerHandle.Value);
                }

                dialog.ShowDialog();
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(OpenGoToDialog), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to open Go To.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                shortcutScope?.Dispose();
            }
        }

        public void OpenSearchTabAndFocus()
        {
            if (_disposed)
            {
                return;
            }

            try
            {
                CTPManager.ActivateSearchForActiveWindow();
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(OpenSearchTabAndFocus), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to open Search.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        public void RunFitShapeTextCommand()
        {
            if (_disposed)
            {
                return;
            }

            try
            {
                NavigatorRibbon.ExecuteFitShapeTextFlow();
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(RunFitShapeTextCommand), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to fit shape text.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        public void ToggleHubPanelCommand()
        {
            if (_disposed)
            {
                return;
            }

            try
            {
                var state = _paneStateService?.CurrentState;
                bool isVisible;
                if (state != null && state.PerMonitorVisibility)
                {
                    var hwnd = GetActiveWindowHandle();
                    var deviceName = hwnd.HasValue ? MonitorHelper.GetMonitorDeviceName(hwnd.Value) : null;
                    if (!string.IsNullOrEmpty(deviceName) &&
                        state.MonitorVisibility.TryGetValue(deviceName, out var monitorVisible))
                    {
                        isVisible = monitorVisible;
                    }
                    else
                    {
                        isVisible = state.IsPaneVisible;
                    }
                }
                else
                {
                    isVisible = state?.IsPaneVisible ?? false;
                }

                CTPManager.SetVisible(!isVisible);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ToggleHubPanelCommand), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to toggle Hub Panel.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        public void OpenNavigatorTab()
        {
            if (_disposed)
            {
                return;
            }

            try
            {
                CTPManager.ActivateNavigatorForActiveWindow();
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(OpenNavigatorTab), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to open Navigator.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        public bool TryGoToInput(string input, out string error)
        {
            error = null;
            if (_disposed)
            {
                error = "XL Hub is not ready.";
                return false;
            }

            if (!GoToParser.TryParse(input, out var target, out error))
            {
                return false;
            }

            var workbook = GetActiveWorkbookForNavigation();
            if (workbook == null)
            {
                error = "No valid Excel workbook is active.";
                return false;
            }

            return TryNavigateToTarget(workbook, target, out error);
        }

        public string GetVersionHighlightInitialText()
        {
            Excel.Workbook workbook = null;
            try
            {
                workbook = GetActiveWorkbookForNavigation();
                var fullName = workbook?.FullName;
                if (!string.IsNullOrWhiteSpace(fullName) &&
                    WorkbookVersionFamilyResolver.TryParseFile(fullName, out var info) &&
                    !string.IsNullOrWhiteSpace(info.VersionToken))
                {
                    return info.VersionToken;
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetVersionHighlightInitialText), exception);
            }
            finally
            {
                TryReleaseComObject(workbook);
            }

            return string.Empty;
        }

        public void OpenVersionHighlightDialog()
        {
            if (_disposed)
            {
                return;
            }

            IDisposable shortcutScope = null;
            try
            {
                shortcutScope = SuspendWorkbookShortcuts();
                var dialog = new VersionHighlightWindow(GetVersionHighlightInitialText());
                var ownerHandle = GetActiveWindowHandle();
                if (ownerHandle.HasValue)
                {
                    new WindowInteropHelper(dialog).Owner = new IntPtr(ownerHandle.Value);
                }

                if (dialog.ShowDialog() == true)
                {
                    System.Windows.Forms.MessageBox.Show(
                        dialog.MatchedRows > 0
                            ? $"Highlighted {dialog.MatchedRows} row(s)."
                            : "No rows matched the entered version.",
                        "XL Hub",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(OpenVersionHighlightDialog), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to open Highlight Version.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                shortcutScope?.Dispose();
            }
        }

        public bool TryHighlightVersionRows(string version, out int matchedRows, out string error)
        {
            matchedRows = 0;
            error = null;

            if (_disposed)
            {
                error = "XL Hub is not ready.";
                return false;
            }

            var normalizedVersion = version?.Trim();
            if (string.IsNullOrEmpty(normalizedVersion))
            {
                error = "Enter a version to highlight.";
                return false;
            }

            Excel.Worksheet worksheet = null;
            Excel.Workbook workbook = null;
            Excel.Range usedRange = null;
            var screenUpdatingChanged = false;
            var previousScreenUpdating = true;
            try
            {
                worksheet = _application?.ActiveSheet as Excel.Worksheet;
                if (worksheet == null)
                {
                    error = "The active sheet is not a worksheet.";
                    return false;
                }

                workbook = worksheet.Parent as Excel.Workbook;
                var workbookKey = ExcelWorkbookIdentity.ResolveKey(workbook);

                usedRange = worksheet.UsedRange;
                if (usedRange == null)
                {
                    return true;
                }

                int firstRow = Convert.ToInt32(usedRange.Row);
                int firstColumn = Convert.ToInt32(usedRange.Column);
                int rowCount;
                int columnCount;
                Excel.Range usedRows = null;
                Excel.Range usedColumns = null;
                try
                {
                    usedRows = usedRange.Rows;
                    usedColumns = usedRange.Columns;
                    rowCount = Convert.ToInt32(usedRows.Count);
                    columnCount = Convert.ToInt32(usedColumns.Count);
                }
                finally
                {
                    TryReleaseComObject(usedRows);
                    TryReleaseComObject(usedColumns);
                }

                if (rowCount <= 0 || columnCount <= 0)
                {
                    return true;
                }

                int lastColumn = firstColumn + columnCount - 1;
                var matchedRowNumbers = FindRowsContainingVersion(
                    worksheet, firstRow, firstColumn, rowCount, columnCount, normalizedVersion);
                if (matchedRowNumbers.Count == 0)
                {
                    return true;
                }

                previousScreenUpdating = _application.ScreenUpdating;
                _application.ScreenUpdating = false;
                screenUpdatingChanged = true;

                var snapshots = new List<VersionHighlightUndoSnapshot>(matchedRowNumbers.Count);
                foreach (var rowNumber in matchedRowNumbers)
                {
                    HighlightRow(worksheet, rowNumber, firstColumn, lastColumn, snapshots);
                }

                RegisterVersionHighlightUndo(workbookKey, worksheet.Name, snapshots);
                matchedRows = matchedRowNumbers.Count;
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryHighlightVersionRows), exception);
                error = $"Unable to highlight rows: {exception.Message}";
                return false;
            }
            finally
            {
                if (screenUpdatingChanged)
                {
                    try
                    {
                        _application.ScreenUpdating = previousScreenUpdating;
                    }
                    catch (Exception exception)
                    {
                        ExcelInteropTrace.TraceComError(nameof(TryHighlightVersionRows), exception);
                    }
                }

                TryReleaseComObject(usedRange);
                TryReleaseComObject(workbook);
                TryReleaseComObject(worksheet);
            }
        }

        private List<int> FindRowsContainingVersion(
            Excel.Worksheet worksheet,
            int firstRow,
            int firstColumn,
            int rowCount,
            int columnCount,
            string version)
        {
            var matchedRows = new List<int>();
            int lastColumn = firstColumn + columnCount - 1;
            int rowsPerBlock = Math.Max(1, VersionHighlightCellsPerBlock / Math.Max(1, columnCount));

            int processed = 0;
            while (processed < rowCount)
            {
                int blockFirstRow = firstRow + processed;
                int blockRows = Math.Min(rowsPerBlock, rowCount - processed);
                int blockLastRow = blockFirstRow + blockRows - 1;

                Excel.Range firstCell = null;
                Excel.Range lastCell = null;
                Excel.Range blockRange = null;
                try
                {
                    firstCell = worksheet.Cells[blockFirstRow, firstColumn] as Excel.Range;
                    lastCell = worksheet.Cells[blockLastRow, lastColumn] as Excel.Range;
                    blockRange = worksheet.Range[firstCell, lastCell];
                    var values = blockRange.Value2;
                    ScanBlockForVersion(values, blockFirstRow, blockRows, columnCount, version, matchedRows);
                }
                finally
                {
                    TryReleaseComObject(blockRange);
                    TryReleaseComObject(lastCell);
                    TryReleaseComObject(firstCell);
                }

                processed += blockRows;
            }

            return matchedRows;
        }

        private static void ScanBlockForVersion(
            object values,
            int blockFirstRow,
            int blockRows,
            int columnCount,
            string version,
            List<int> matchedRows)
        {
            if (values is object[,] grid)
            {
                int rowLower = grid.GetLowerBound(0);
                int colLower = grid.GetLowerBound(1);
                for (int rowOffset = 0; rowOffset < blockRows; rowOffset++)
                {
                    int absoluteRow = blockFirstRow + rowOffset;
                    for (int columnOffset = 0; columnOffset < columnCount; columnOffset++)
                    {
                        var cellValue = grid[rowLower + rowOffset, colLower + columnOffset];
                        if (CellContainsVersion(cellValue, version))
                        {
                            matchedRows.Add(absoluteRow);
                            break;
                        }
                    }
                }
            }
            else if (CellContainsVersion(values, version))
            {
                // Single-cell block (one row, one column).
                matchedRows.Add(blockFirstRow);
            }
        }

        private static bool CellContainsVersion(object cellValue, string version)
        {
            if (cellValue == null)
            {
                return false;
            }

            var text = cellValue as string ??
                       Convert.ToString(cellValue, System.Globalization.CultureInfo.InvariantCulture);
            return !string.IsNullOrEmpty(text) &&
                   text.IndexOf(version, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private void HighlightRow(
            Excel.Worksheet worksheet,
            int rowNumber,
            int firstColumn,
            int lastColumn,
            List<VersionHighlightUndoSnapshot> snapshots)
        {
            int columnCount = lastColumn - firstColumn + 1;
            var cellFills = new VersionHighlightCellFill[columnCount];

            // Snapshot the original fill of each cell so the row can be restored on undo.
            for (int offset = 0; offset < columnCount; offset++)
            {
                Excel.Range cell = null;
                Excel.Interior interior = null;
                try
                {
                    cell = worksheet.Cells[rowNumber, firstColumn + offset] as Excel.Range;
                    interior = cell.Interior;
                    int colorIndex = Convert.ToInt32(interior.ColorIndex);
                    cellFills[offset] = colorIndex == (int)Excel.XlColorIndex.xlColorIndexNone
                        ? new VersionHighlightCellFill(false, 0)
                        : new VersionHighlightCellFill(true, Convert.ToInt32(interior.Color));
                }
                finally
                {
                    TryReleaseComObject(interior);
                    TryReleaseComObject(cell);
                }
            }

            snapshots.Add(new VersionHighlightUndoSnapshot(rowNumber, firstColumn, cellFills));

            // Apply the yellow fill across the row in a single write.
            Excel.Range firstCell = null;
            Excel.Range lastCell = null;
            Excel.Range rowRange = null;
            Excel.Interior rowInterior = null;
            try
            {
                firstCell = worksheet.Cells[rowNumber, firstColumn] as Excel.Range;
                lastCell = worksheet.Cells[rowNumber, lastColumn] as Excel.Range;
                rowRange = worksheet.Range[firstCell, lastCell];
                rowInterior = rowRange.Interior;
                rowInterior.Color = VersionHighlightYellowOle;
            }
            finally
            {
                TryReleaseComObject(rowInterior);
                TryReleaseComObject(rowRange);
                TryReleaseComObject(lastCell);
                TryReleaseComObject(firstCell);
            }
        }

        public void UndoLastVersionHighlight()
        {
            if (_disposed)
            {
                return;
            }

            var undoState = ConsumeVersionHighlightUndoState();
            if (undoState == null || undoState.Snapshots.Count == 0)
            {
                return;
            }

            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            var screenUpdatingChanged = false;
            var previousScreenUpdating = true;
            try
            {
                workbook = FindWorkbookByKey(undoState.WorkbookKey);
                if (workbook == null)
                {
                    System.Windows.Forms.MessageBox.Show(
                        "The workbook for the last highlight is no longer open, so it cannot be undone.",
                        "XL Hub",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                worksheet = FindSheet(workbook, undoState.SheetName) as Excel.Worksheet;
                if (worksheet == null)
                {
                    System.Windows.Forms.MessageBox.Show(
                        $"Sheet '{undoState.SheetName}' is no longer available, so the highlight cannot be undone.",
                        "XL Hub",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                previousScreenUpdating = _application.ScreenUpdating;
                _application.ScreenUpdating = false;
                screenUpdatingChanged = true;

                foreach (var snapshot in undoState.Snapshots)
                {
                    RestoreRowFill(worksheet, snapshot);
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(UndoLastVersionHighlight), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to undo the last highlight.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
            }
            finally
            {
                if (screenUpdatingChanged)
                {
                    try
                    {
                        _application.ScreenUpdating = previousScreenUpdating;
                    }
                    catch (Exception exception)
                    {
                        ExcelInteropTrace.TraceComError(nameof(UndoLastVersionHighlight), exception);
                    }
                }

                TryReleaseComObject(worksheet);
                TryReleaseComObject(workbook);
            }
        }

        private void RestoreRowFill(Excel.Worksheet worksheet, VersionHighlightUndoSnapshot snapshot)
        {
            for (int offset = 0; offset < snapshot.Cells.Count; offset++)
            {
                var fill = snapshot.Cells[offset];
                Excel.Range cell = null;
                Excel.Interior interior = null;
                try
                {
                    cell = worksheet.Cells[snapshot.Row, snapshot.FirstColumn + offset] as Excel.Range;
                    interior = cell.Interior;
                    if (fill.HadFill)
                    {
                        interior.Color = fill.OleColor;
                    }
                    else
                    {
                        interior.ColorIndex = Excel.XlColorIndex.xlColorIndexNone;
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(RestoreRowFill), exception);
                }
                finally
                {
                    TryReleaseComObject(interior);
                    TryReleaseComObject(cell);
                }
            }
        }

        private void RegisterVersionHighlightUndo(
            string workbookKey,
            string sheetName,
            IReadOnlyList<VersionHighlightUndoSnapshot> snapshots)
        {
            ClearVersionHighlightUndoState();

            if (snapshots == null || snapshots.Count == 0)
            {
                return;
            }

            if (string.IsNullOrWhiteSpace(workbookKey) || string.IsNullOrWhiteSpace(sheetName))
            {
                return;
            }

            try
            {
                StoreVersionHighlightUndoState(new VersionHighlightUndoState(workbookKey, sheetName, snapshots));
                _application?.OnUndo("Undo Highlight Version", VersionHighlightUndoCommand.CommandName);
            }
            catch (Exception exception)
            {
                ClearVersionHighlightUndoState();
                ExcelInteropTrace.TraceComError(nameof(RegisterVersionHighlightUndo), exception);
            }
        }

        private void StoreVersionHighlightUndoState(VersionHighlightUndoState undoState)
        {
            lock (_versionHighlightUndoSync)
            {
                _lastVersionHighlightUndoState = undoState;
            }
        }

        private VersionHighlightUndoState ConsumeVersionHighlightUndoState()
        {
            lock (_versionHighlightUndoSync)
            {
                var undoState = _lastVersionHighlightUndoState;
                _lastVersionHighlightUndoState = null;
                return undoState;
            }
        }

        private void ClearVersionHighlightUndoState()
        {
            lock (_versionHighlightUndoSync)
            {
                _lastVersionHighlightUndoState = null;
            }
        }

        public bool CanSyncWorkbooks(string key1, string key2)
        {
            if (string.IsNullOrWhiteSpace(key1) ||
                string.IsNullOrWhiteSpace(key2) ||
                ExcelWorkbookIdentity.EqualsKey(key1, key2) ||
                FindWorkbookByKey(key1) == null ||
                FindWorkbookByKey(key2) == null)
            {
                return false;
            }

            var mode = _paneStateService.CurrentState.WorkbookMonitorMode;
            if (mode == WorkbookMonitorMode.All)
            {
                return true;
            }

            IReadOnlyList<WorkbookWindowMonitorSignature> monitors;
            lock (_nativeSheetMetadataSync)
            {
                monitors = _lastObservedWorkbookWindowMonitors ?? Array.Empty<WorkbookWindowMonitorSignature>();
            }

            var monitor1 = GetWorkbookMonitorDeviceName(monitors, key1);
            var monitor2 = GetWorkbookMonitorDeviceName(monitors, key2);
            if (string.IsNullOrWhiteSpace(monitor1) || string.IsNullOrWhiteSpace(monitor2))
            {
                var currentMonitors = CaptureWorkbookWindowMonitorSignatures();
                monitor1 = GetWorkbookMonitorDeviceName(currentMonitors, key1);
                monitor2 = GetWorkbookMonitorDeviceName(currentMonitors, key2);
            }

            return !string.IsNullOrWhiteSpace(monitor1) &&
                   string.Equals(monitor1, monitor2, StringComparison.OrdinalIgnoreCase);
        }

        public void SwitchToAdjacentWorkbook(bool next)
        {
            try
            {
                var allWorkbooks = _catalogService.GetAllWorkbooks();
                var savedOrder = _paneStateService.CurrentState.WorkbookOrder ?? Array.Empty<string>();
                var mode = _paneStateService.CurrentState.WorkbookMonitorMode;
                var activeWindowHandle = _catalogService.GetActiveWindowHandle();
                var ordered = ApplyWorkbookOrder(allWorkbooks, savedOrder);
                var candidates = GetShortcutCandidates(ordered, mode, activeWindowHandle);

                if (candidates.Count < 2)
                {
                    return;
                }

                var activeIndex = -1;
                for (var index = 0; index < candidates.Count; index++)
                {
                    if (candidates[index].IsActive)
                    {
                        activeIndex = index;
                        break;
                    }
                }

                if (activeIndex < 0)
                {
                    return;
                }

                var targetIndex = next
                    ? (activeIndex + 1) % candidates.Count
                    : (activeIndex - 1 + candidates.Count) % candidates.Count;
                var target = candidates[targetIndex];
                ActivateWorkbook(target.Key, ResolveWindowOnMonitor(target, activeWindowHandle));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SwitchToAdjacentWorkbook), exception);
            }
        }

        public void SwitchToLinkedWorkbook()
        {
            try
            {
                var activeKey = _catalogService.GetActiveWorkbookKey();
                if (string.IsNullOrWhiteSpace(activeKey))
                {
                    return;
                }

                var matchingGroup = _paneStateService.CurrentState.WorkbookSyncGroups?
                    .FirstOrDefault(group => group.Contains(activeKey));
                if (matchingGroup == null)
                {
                    return;
                }

                var partnerKey = matchingGroup.GetPartnerKey(activeKey);
                if (string.IsNullOrWhiteSpace(partnerKey) ||
                    ExcelWorkbookIdentity.EqualsKey(activeKey, partnerKey))
                {
                    return;
                }

                var allWorkbooks = _catalogService.GetAllWorkbooks();
                var target = allWorkbooks.FirstOrDefault(workbook =>
                    ExcelWorkbookIdentity.EqualsKey(workbook.Key, partnerKey));
                if (target == null)
                {
                    return;
                }

                var activeWindowHandle = _catalogService.GetActiveWindowHandle();
                ActivateWorkbook(target.Key, ResolveWindowOnMonitor(target, activeWindowHandle));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SwitchToLinkedWorkbook), exception);
            }
        }

        public void ActivateWorkbook(string workbookKey) => ActivateWorkbook(workbookKey, null);

        public void ActivateWorkbook(string workbookKey, int? targetWindowHandle)
        {
            if (string.IsNullOrWhiteSpace(workbookKey))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        ExcelInteropTrace.TraceDebug(
                            $"ActivateWorkbook skipped because workbook key was not found: '{workbookKey}'.");
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey, targetWindowHandle);
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ActivateWorkbook), exception);
                }
            });
        }

        public void OpenWorkbookByPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    _application.Workbooks.Open(path);
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(OpenWorkbookByPath), exception);
                }
            });
        }

        public void CaptureVisualBookmarkFromShortcut()
        {
            if (_disposed)
            {
                return;
            }

            try
            {
                VisualBookmarkCaptureRequested?.Invoke(this, EventArgs.Empty);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(CaptureVisualBookmarkFromShortcut), exception);
            }
        }

        public void CaptureCurrentSelectionBookmark(Action<BookmarkCaptureResult> onCompleted)
        {
            if (_disposed)
            {
                PublishBookmarkCaptureResult(
                    onCompleted,
                    BookmarkCaptureResult.Failure("Bookmark capture service is no longer available."));
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (_disposed)
                {
                    return;
                }

                Excel.Workbook workbook = null;
                Excel.Range selection = null;
                Excel.Areas areas = null;
                Excel.Range area = null;
                Excel.Worksheet worksheet = null;
                Excel.Range captureRange = null;
                try
                {
                    workbook = _application?.ActiveWorkbook;
                    if (workbook == null ||
                        workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                    {
                        PublishBookmarkCaptureResult(
                            onCompleted,
                            BookmarkCaptureResult.Failure("No supported active workbook is available."));
                        return;
                    }

                    selection = _application?.Selection as Excel.Range;
                    if (selection == null)
                    {
                        PublishBookmarkCaptureResult(
                            onCompleted,
                            BookmarkCaptureResult.Failure("Select a cell or range to bookmark."));
                        return;
                    }

                    areas = selection.Areas;
                    area = areas != null && areas.Count > 1 ? areas[1] : selection;

                    worksheet = area.Worksheet as Excel.Worksheet;
                    if (worksheet == null)
                    {
                        PublishBookmarkCaptureResult(
                            onCompleted,
                            BookmarkCaptureResult.Failure("No supported active worksheet is available."));
                        return;
                    }

                    var workbookName = workbook.Name;
                    var fullPath = string.IsNullOrWhiteSpace(workbook.Path) ? null : workbook.FullName;
                    var workbookKey = ExcelWorkbookIdentity.ResolveKey(workbook);
                    var sheetName = worksheet.Name;

                    dynamic areaDynamic = area;
                    var cellAddress = areaDynamic.Address[false, false, Excel.XlReferenceStyle.xlA1] as string;

                    var isSingleCell = area.Rows.Count == 1 && area.Columns.Count == 1;
                    captureRange = ResolveBookmarkCaptureRange(area, isSingleCell);

                    byte[] thumbnailPng = null;
                    if (captureRange != null)
                    {
                        TryRenderRangeThumbnail(captureRange, out thumbnailPng);
                    }

                    string namedRangeName = null;
                    if (_paneStateService.CurrentState.BookmarkTrackCellPosition)
                    {
                        namedRangeName = TryCreateBookmarkNamedRange(workbook, area);
                    }

                    PublishBookmarkCaptureResult(
                        onCompleted,
                        new BookmarkCaptureResult(
                            true,
                            workbookKey,
                            workbookName,
                            fullPath,
                            sheetName,
                            cellAddress,
                            thumbnailPng,
                            namedRangeName: namedRangeName));
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(CaptureCurrentSelectionBookmark), exception);
                    PublishBookmarkCaptureResult(
                        onCompleted,
                        BookmarkCaptureResult.Failure(exception.Message));
                }
                finally
                {
                    if (!ReferenceEquals(captureRange, area) && !ReferenceEquals(captureRange, selection))
                    {
                        TryReleaseComObject(captureRange);
                    }

                    if (!ReferenceEquals(area, selection))
                    {
                        TryReleaseComObject(area);
                    }

                    TryReleaseComObject(areas);
                    TryReleaseComObject(worksheet);
                    TryReleaseComObject(selection);
                    TryReleaseComObject(workbook);
                }
            });
        }

        private Excel.Range ResolveBookmarkCaptureRange(Excel.Range area, bool isSingleCell)
        {
            const int maxRows = 60;
            const int maxColumns = 30;

            try
            {
                var candidate = area;
                if (isSingleCell)
                {
                    Excel.Window activeWindow = null;
                    try
                    {
                        activeWindow = _application?.ActiveWindow;
                        var visibleRange = activeWindow?.VisibleRange;
                        if (visibleRange != null)
                        {
                            candidate = visibleRange;
                        }
                    }
                    finally
                    {
                        TryReleaseComObject(activeWindow);
                    }
                }

                Excel.Range candidateRows = null;
                Excel.Range candidateColumns = null;
                int rows;
                int columns;
                try
                {
                    candidateRows = candidate.Rows;
                    candidateColumns = candidate.Columns;
                    rows = candidateRows.Count;
                    columns = candidateColumns.Count;
                }
                finally
                {
                    TryReleaseComObject(candidateRows);
                    TryReleaseComObject(candidateColumns);
                }

                if (rows > maxRows || columns > maxColumns)
                {
                    dynamic candidateDynamic = candidate;
                    var clamped = candidateDynamic.Resize[Math.Min(rows, maxRows), Math.Min(columns, maxColumns)] as Excel.Range;
                    if (!ReferenceEquals(candidate, area))
                    {
                        TryReleaseComObject(candidate);
                    }

                    return clamped ?? area;
                }

                return candidate;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ResolveBookmarkCaptureRange), exception);
                return area;
            }
        }

        private bool TryRenderRangeThumbnail(Excel.Range range, out byte[] pngBytes)
        {
            pngBytes = null;
            if (range == null)
            {
                return false;
            }

            System.Drawing.Image clipboardImage = null;
            try
            {
                range.CopyPicture(Excel.XlPictureAppearance.xlScreen, Excel.XlCopyPictureFormat.xlBitmap);

                // CopyPicture is synchronous for an in-process STA caller, so the image is normally
                // available immediately. We retry a few times for transient OLE clipboard contention,
                // but must NOT pump the message queue here (Application.DoEvents) — doing so would
                // re-enter Excel mid-macro while we still hold live COM references.
                for (var attempt = 0; attempt < 5 && clipboardImage == null; attempt++)
                {
                    try
                    {
                        if (System.Windows.Forms.Clipboard.ContainsImage())
                        {
                            clipboardImage = System.Windows.Forms.Clipboard.GetImage();
                        }
                    }
                    catch (System.Runtime.InteropServices.ExternalException)
                    {
                    }

                    if (clipboardImage == null)
                    {
                        System.Threading.Thread.Sleep(15);
                    }
                }

                if (clipboardImage == null)
                {
                    return false;
                }

                pngBytes = RenderThumbnailPng(clipboardImage);
                return pngBytes != null;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryRenderRangeThumbnail), exception);
                return false;
            }
            finally
            {
                clipboardImage?.Dispose();
            }
        }

        private static byte[] RenderThumbnailPng(System.Drawing.Image source)
        {
            const int maxWidth = 240;
            const int maxHeight = 160;

            var scale = Math.Min(
                (double)maxWidth / source.Width,
                (double)maxHeight / source.Height);
            if (scale > 1.0 || double.IsNaN(scale) || double.IsInfinity(scale))
            {
                scale = 1.0;
            }

            var targetWidth = Math.Max(1, (int)Math.Round(source.Width * scale));
            var targetHeight = Math.Max(1, (int)Math.Round(source.Height * scale));

            using (var bitmap = new System.Drawing.Bitmap(targetWidth, targetHeight, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
            {
                using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
                {
                    graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                    graphics.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                    graphics.Clear(System.Drawing.Color.White);
                    graphics.DrawImage(source, new System.Drawing.Rectangle(0, 0, targetWidth, targetHeight));
                }

                using (var stream = new System.IO.MemoryStream())
                {
                    bitmap.Save(stream, System.Drawing.Imaging.ImageFormat.Png);
                    return stream.ToArray();
                }
            }
        }

        private static void PublishBookmarkCaptureResult(
            Action<BookmarkCaptureResult> onCompleted,
            BookmarkCaptureResult result)
        {
            if (onCompleted == null)
            {
                return;
            }

            try
            {
                onCompleted(result ?? BookmarkCaptureResult.Failure("Unknown error."));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishBookmarkCaptureResult), exception);
            }
        }

        public void ActivateBookmarkCell(
            string workbookKey,
            string sheetName,
            string cellAddress,
            string namedRangeName,
            Action<CellActivationCompletion> onCompleted = null)
        {
            if (string.IsNullOrWhiteSpace(namedRangeName))
            {
                ActivateCell(workbookKey, sheetName, cellAddress, onCompleted);
                return;
            }

            if (_disposed)
            {
                PublishCellActivationCompletion(
                    onCompleted,
                    new CellActivationCompletion(
                        false,
                        new InvalidOperationException("Cell activation service is no longer available.")));
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (_disposed)
                {
                    return;
                }

                Excel.Workbook workbook = null;
                Excel.Range targetRange = null;
                Excel.Worksheet worksheet = null;
                object fallbackSheet = null;
                try
                {
                    workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        PublishCellActivationCompletion(
                            onCompleted,
                            new CellActivationCompletion(
                                false,
                                new InvalidOperationException("The workbook for this location is no longer open.")));
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey);

                    targetRange = TryResolveBookmarkNamedRange(workbook, namedRangeName);
                    if (targetRange == null)
                    {
                        // Named range is missing (e.g. a different file version) — fall back to the static A1 address.
                        fallbackSheet = FindSheet(workbook, sheetName);
                        if (fallbackSheet != null)
                        {
                            dynamic dynamicSheet = fallbackSheet;
                            dynamicSheet.Activate();
                            targetRange = dynamicSheet.Range[cellAddress] as Excel.Range;
                            if (targetRange != null)
                            {
                                targetRange.Select();
                                PublishCellActivationCompletion(
                                    onCompleted,
                                    new CellActivationCompletion(true, sheetName: sheetName, cellAddress: cellAddress));
                                return;
                            }
                        }

                        PublishCellActivationCompletion(
                            onCompleted,
                            new CellActivationCompletion(
                                false,
                                new InvalidOperationException("The saved cell could not be found.")));
                        return;
                    }

                    worksheet = targetRange.Worksheet as Excel.Worksheet;
                    worksheet?.Activate();
                    targetRange.Select();

                    dynamic rangeDynamic = targetRange;
                    var resolvedSheet = worksheet?.Name ?? sheetName;
                    var resolvedAddress = rangeDynamic.Address[false, false, Excel.XlReferenceStyle.xlA1] as string;
                    PublishCellActivationCompletion(
                        onCompleted,
                        new CellActivationCompletion(true, sheetName: resolvedSheet, cellAddress: resolvedAddress));
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ActivateBookmarkCell), exception);
                    PublishCellActivationCompletion(onCompleted, new CellActivationCompletion(false, exception));
                }
                finally
                {
                    TryReleaseComObject(targetRange);
                    TryReleaseComObject(worksheet);
                    TryReleaseComObject(fallbackSheet);
                    TryReleaseComObject(workbook);
                }
            });
        }

        public void DeleteBookmarkNamedRange(string workbookKey, string namedRangeName)
        {
            if (string.IsNullOrWhiteSpace(workbookKey) ||
                string.IsNullOrWhiteSpace(namedRangeName) ||
                _disposed)
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (_disposed)
                {
                    return;
                }

                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    TryDeleteWorkbookName(workbook, namedRangeName);
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(DeleteBookmarkNamedRange), exception);
                }
            });
        }

        private string TryCreateBookmarkNamedRange(Excel.Workbook workbook, Excel.Range area)
        {
            try
            {
                var worksheet = area?.Worksheet as Excel.Worksheet;
                if (workbook == null || worksheet == null)
                {
                    return null;
                }

                var rangeName = "XLHub_BM_" + Guid.NewGuid().ToString("N");
                TryDeleteWorkbookName(workbook, rangeName);

                var refersToFormula = BuildRefersToFormula(worksheet, area);
                var createdName = workbook.Names.Add(Name: rangeName, RefersTo: refersToFormula);
                if (createdName != null)
                {
                    createdName.Visible = false;
                }

                return rangeName;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryCreateBookmarkNamedRange), exception);
                return null;
            }
        }

        private Excel.Range TryResolveBookmarkNamedRange(Excel.Workbook workbook, string namedRangeName)
        {
            var workbookName = FindWorkbookName(workbook, namedRangeName);
            if (workbookName == null)
            {
                return null;
            }

            Excel.Range refersToRange = null;
            try
            {
                refersToRange = workbookName.RefersToRange as Excel.Range;
                var firstCell = GetFirstCell(refersToRange);
                if (!ReferenceEquals(firstCell, refersToRange))
                {
                    TryReleaseComObject(refersToRange);
                }

                return firstCell;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryResolveBookmarkNamedRange), exception);
                TryReleaseComObject(refersToRange);
                return null;
            }
            finally
            {
                TryReleaseComObject(workbookName);
            }
        }

        private static Excel.Name FindWorkbookName(Excel.Workbook workbook, string namedRangeName)
        {
            if (workbook == null || string.IsNullOrWhiteSpace(namedRangeName))
            {
                return null;
            }

            try
            {
                return workbook.Names.Item(namedRangeName) as Excel.Name;
            }
            catch (Exception)
            {
            }

            try
            {
                foreach (Excel.Name workbookName in workbook.Names)
                {
                    var isMatch = false;
                    try
                    {
                        isMatch = string.Equals(workbookName.Name, namedRangeName, StringComparison.OrdinalIgnoreCase);
                    }
                    catch (Exception)
                    {
                    }

                    if (isMatch)
                    {
                        return workbookName;
                    }

                    TryReleaseComObject(workbookName);
                }
            }
            catch (Exception)
            {
            }

            return null;
        }

        private static Excel.Range GetFirstCell(Excel.Range range)
        {
            if (range == null)
            {
                return null;
            }

            object cells = null;
            try
            {
                dynamic cellsDynamic = range.Cells;
                cells = cellsDynamic;
                return cellsDynamic[1, 1] as Excel.Range;
            }
            catch (Exception)
            {
                return range;
            }
            finally
            {
                if (!ReferenceEquals(cells, range))
                {
                    TryReleaseComObject(cells);
                }
            }
        }

        private static void TryDeleteWorkbookName(Excel.Workbook workbook, string namedRangeName)
        {
            try
            {
                var workbookName = FindWorkbookName(workbook, namedRangeName);
                workbookName?.Delete();
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryDeleteWorkbookName), exception);
            }
        }

        private static string BuildRefersToFormula(Excel.Worksheet worksheet, Excel.Range range)
        {
            dynamic rangeDynamic = range;
            var address = rangeDynamic.Address[true, true, Excel.XlReferenceStyle.xlA1, false] as string;
            return "=" + QuoteWorksheetName(worksheet?.Name) + "!" + address;
        }

        private static string QuoteWorksheetName(string sheetName)
        {
            return "'" + (sheetName ?? string.Empty).Replace("'", "''") + "'";
        }

        public void CloseWorkbook(string workbookKey)
        {
            if (string.IsNullOrWhiteSpace(workbookKey))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    FindWorkbookByKey(workbookKey)?.Close();
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(CloseWorkbook), exception);
                }
            });
        }

        public void ActivateSheet(string workbookKey, string sheetName, int sheetIndex)
        {
            if (string.IsNullOrWhiteSpace(workbookKey) ||
                (string.IsNullOrWhiteSpace(sheetName) && sheetIndex <= 0))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey);

                    var sheet = FindSheet(workbook, sheetName, sheetIndex);
                    if (sheet != null)
                    {
                        ((dynamic)sheet).Activate();
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ActivateSheet), exception);
                }
            });
        }

        public void MoveSheet(string workbookKey, int fromIndex, int toIndex, bool insertAfterTarget)
        {
            if (string.IsNullOrWhiteSpace(workbookKey) ||
                fromIndex <= 0 ||
                toIndex <= 0 ||
                fromIndex == toIndex)
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey);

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
                    ExcelInteropTrace.TraceComError(nameof(MoveSheet), exception);
                }

                InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);
            });
        }

        public void RenameSheet(string workbookKey, string oldName, string newName)
        {
            if (string.IsNullOrWhiteSpace(workbookKey) ||
                string.IsNullOrWhiteSpace(oldName) ||
                string.IsNullOrWhiteSpace(newName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey);

                    var sheet = FindSheet(workbook, oldName);
                    if (sheet != null)
                    {
                        ((dynamic)sheet).Name = newName.Trim();
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(RenameSheet), exception);
                }

                InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);
            });
        }

        public void DeleteSheet(string workbookKey, string sheetName)
        {
            if (string.IsNullOrWhiteSpace(workbookKey) || string.IsNullOrWhiteSpace(sheetName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey);

                    var sheet = FindSheet(workbook, sheetName);
                    if (sheet != null)
                    {
                        ((dynamic)sheet).Delete();
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(DeleteSheet), exception);
                }

                InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);
            });
        }

        public void DuplicateSheet(string workbookKey, string sheetName)
        {
            if (string.IsNullOrWhiteSpace(workbookKey) || string.IsNullOrWhiteSpace(sheetName))
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey);

                    var sheet = FindSheet(workbook, sheetName);
                    if (sheet != null)
                    {
                        ((dynamic)sheet).Copy(After: sheet);
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(DuplicateSheet), exception);
                }

                InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);
            });
        }

        public int SearchCells(
            SearchMatchOptions options,
            Action<SearchExecutionUpdate> onUpdate)
        {
            if (_disposed)
            {
                PublishSearchUpdateWhenDisposed(onUpdate);
                return 0;
            }

            return _searchService.SearchCells(options, onUpdate);
        }

        public void CancelSearch(int requestId)
        {
            if (_disposed || requestId <= 0)
            {
                return;
            }

            _searchService.CancelSearch(requestId);
        }

        public void ActivateSearchResult(
            SearchResultItem result,
            SearchActivationRequest request = null,
            Action<SearchActivationCompletion> onCompleted = null)
        {
            if (result == null)
            {
                PublishSearchActivationCompletionWhenUnavailable(request, onCompleted);
                return;
            }

            if (_disposed)
            {
                PublishSearchActivationCompletionWhenUnavailable(request, onCompleted);
                return;
            }

            _searchService.ActivateSearchResult(result, request, onCompleted);
        }

        public void ReplaceMatch(
            SearchResultItem result,
            SearchMatchOptions options,
            string replacementText)
        {
            if (result == null)
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (_disposed)
                {
                    return;
                }

                _searchService.ReplaceMatch(result, options, replacementText);
            });
        }

        public void ReplaceAllMatches(
            SearchMatchOptions options,
            string replacementText,
            Action<ReplaceAllExecutionUpdate> onUpdate)
        {
            if (_disposed)
            {
                PublishReplaceAllUpdateWhenDisposed(onUpdate);
                return;
            }

            _searchService.ReplaceAllMatches(options, replacementText, onUpdate);
        }

        public void ActivateCell(
            string workbookKey,
            string sheetName,
            string cellAddress,
            Action<CellActivationCompletion> onCompleted = null)
        {
            if (string.IsNullOrWhiteSpace(workbookKey) ||
                string.IsNullOrWhiteSpace(sheetName) ||
                string.IsNullOrWhiteSpace(cellAddress))
            {
                PublishCellActivationCompletion(
                    onCompleted,
                    new CellActivationCompletion(
                        false,
                        new InvalidOperationException("A workbook, sheet, and cell address are required.")));
                return;
            }

            if (_disposed)
            {
                PublishCellActivationCompletion(
                    onCompleted,
                    new CellActivationCompletion(
                        false,
                        new InvalidOperationException("Cell activation service is no longer available.")));
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var workbook = FindWorkbookByKey(workbookKey);
                    if (workbook == null)
                    {
                        PublishCellActivationCompletion(
                            onCompleted,
                            new CellActivationCompletion(
                                false,
                                new InvalidOperationException("The workbook for this location is no longer open.")));
                        return;
                    }

                    ActivateWorkbookIfNeeded(workbook, workbookKey);

                    var sheet = FindSheet(workbook, sheetName);
                    if (sheet == null)
                    {
                        PublishCellActivationCompletion(
                            onCompleted,
                            new CellActivationCompletion(
                                false,
                                new InvalidOperationException("The saved sheet could not be found.")));
                        return;
                    }

                    dynamic dynamicSheet = sheet;
                    dynamicSheet.Activate();

                    dynamic targetRange = dynamicSheet.Range[cellAddress];
                    if (targetRange == null)
                    {
                        PublishCellActivationCompletion(
                            onCompleted,
                            new CellActivationCompletion(
                                false,
                                new InvalidOperationException("The saved cell could not be found.")));
                        return;
                    }

                    targetRange.Select();
                    PublishCellActivationCompletion(onCompleted, new CellActivationCompletion(true));
                }
                catch (COMException exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ActivateCell), exception);
                    PublishCellActivationCompletion(onCompleted, new CellActivationCompletion(false, exception));
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ActivateCell), exception);
                    PublishCellActivationCompletion(onCompleted, new CellActivationCompletion(false, exception));
                }
            });
        }

        public ShapeTextFitSummary FitActiveSheetShapeText()
        {
            var summary = new ShapeTextFitSummary();
            if (_disposed)
            {
                summary.Failed++;
                summary.AddMessage("Excel interop service is no longer available.");
                return summary;
            }

            Excel.Worksheet worksheet = null;
            Excel.Workbook workbook = null;
            object shapesCollection = null;
            try
            {
                worksheet = _application?.ActiveSheet as Excel.Worksheet;
                if (worksheet == null)
                {
                    summary.AddMessage("The active sheet is not a worksheet.");
                    return summary;
                }

                workbook = worksheet.Parent as Excel.Workbook;
                var workbookKey = ExcelWorkbookIdentity.ResolveKey(workbook);
                var undoSnapshots = new List<ShapeTextFitUndoSnapshot>();
                var visibleRight = TryGetVisibleRightBoundary(out var measuredVisibleRight)
                    ? measuredVisibleRight
                    : double.PositiveInfinity;

                shapesCollection = worksheet.Shapes;
                var shapeCount = Convert.ToInt32(((dynamic)shapesCollection).Count);
                for (var index = 1; index <= shapeCount; index++)
                {
                    Excel.Shape shape = null;
                    try
                    {
                        shape = (Excel.Shape)((dynamic)shapesCollection).Item(index);
                        ProcessShapeRecursive(
                            shape,
                            visibleRight,
                            summary,
                            worksheet.Name,
                            null,
                            Array.Empty<string>(),
                            undoSnapshots);
                    }
                    finally
                    {
                        TryReleaseComObject(shape);
                    }
                }

                if (summary.Scanned == 0)
                {
                    summary.AddMessage("No shapes were found on the active sheet.");
                }

                RegisterShapeTextFitUndo(workbookKey, worksheet.Name, undoSnapshots, summary);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(FitActiveSheetShapeText), exception);
                summary.Failed++;
                summary.AddMessage($"Unable to scan shapes on the active sheet: {exception.Message}");
            }
            finally
            {
                TryReleaseComObject(shapesCollection);
                TryReleaseComObject(workbook);
                TryReleaseComObject(worksheet);
            }

            return summary;
        }

        /// <summary>
        /// Samples the active worksheet's appearance PROGRESSIVELY on the macro thread, publishing
        /// partial <see cref="SheetMap"/> snapshots via <paramref name="onUpdate"/> as it fills in
        /// (so Excel never freezes). A newer request cancels any in-flight session. Each published
        /// map is a pure-data clone; the caller marshals to the UI thread.
        /// </summary>
        public void RequestActiveSheetMapProgressive(long requestId, Action<SheetMap> onUpdate)
        {
            if (onUpdate == null)
            {
                return;
            }

            if (_disposed)
            {
                onUpdate(null);
                return;
            }

            MinimapSamplingSession session;
            lock (_minimapSync)
            {
                _currentMinimapSession?.RequestCancel();
                session = new MinimapSamplingSession(requestId, onUpdate);
                _currentMinimapSession = session;
            }

            ExcelAsyncUtil.QueueAsMacro(() => StartMinimapSession(session));
        }

        private bool IsCurrentMinimapSession(MinimapSamplingSession session)
        {
            if (session == null)
            {
                return false;
            }

            lock (_minimapSync)
            {
                return ReferenceEquals(_currentMinimapSession, session);
            }
        }

        private void ClearMinimapSession(MinimapSamplingSession session)
        {
            lock (_minimapSync)
            {
                if (ReferenceEquals(_currentMinimapSession, session))
                {
                    _currentMinimapSession = null;
                }
            }
        }

        private void StartMinimapSession(MinimapSamplingSession session)
        {
            if (_disposed || !IsCurrentMinimapSession(session))
            {
                return;
            }

            var requestId = session.RequestId;

            Excel.Worksheet worksheet = null;
            Excel.Workbook workbook = null;
            Excel.Range usedRange = null;
            Excel.Range usedRows = null;
            Excel.Range usedColumns = null;
            object shapesCollection = null;
            Excel.Window window = null;
            try
            {
                worksheet = _application?.ActiveSheet as Excel.Worksheet;
                if (worksheet == null)
                {
                    PublishMinimapMap(session, BuildEmptyMap(requestId, null, null));
                    ClearMinimapSession(session);
                    return;
                }

                workbook = worksheet.Parent as Excel.Workbook;
                var plan = new MinimapScanPlan
                {
                    WorkbookKey = ExcelWorkbookIdentity.ResolveKey(workbook),
                    SheetName = worksheet.Name
                };

                usedRange = worksheet.UsedRange;
                if (usedRange == null)
                {
                    PublishMinimapMap(session, BuildEmptyMap(requestId, plan.WorkbookKey, plan.SheetName));
                    ClearMinimapSession(session);
                    return;
                }

                usedRows = usedRange.Rows;
                usedColumns = usedRange.Columns;
                plan.UsedFirstRow = Convert.ToInt32(usedRange.Row);
                plan.UsedFirstColumn = Convert.ToInt32(usedRange.Column);
                plan.UsedRowCount = Math.Min(MinimapMaxUsedRows, Convert.ToInt32(usedRows.Count));
                plan.UsedColumnCount = Math.Min(MinimapMaxUsedColumns, Convert.ToInt32(usedColumns.Count));

                SheetMapBuilder.ComputeGridSize(plan.UsedRowCount, plan.UsedColumnCount, out var gridWidth, out var gridHeight);
                plan.GridWidth = gridWidth;
                plan.GridHeight = gridHeight;
                plan.ColumnStart = SheetMapBuilder.BuildBoundaries(plan.UsedFirstColumn, plan.UsedColumnCount, gridWidth);
                plan.RowStart = SheetMapBuilder.BuildBoundaries(plan.UsedFirstRow, plan.UsedRowCount, gridHeight);

                var dataRects = new List<SheetRegionRect>();
                var dataTruncated = false;
                CollectSpecialCellRects(usedRange, Excel.XlCellType.xlCellTypeConstants, dataRects, MinimapMaxAreas, ref dataTruncated);
                CollectSpecialCellRects(usedRange, Excel.XlCellType.xlCellTypeFormulas, dataRects, MinimapMaxAreas, ref dataTruncated);
                plan.DataTruncated = dataTruncated;
                plan.TextMask = SheetMapBuilder.RasterizeMask(dataRects, plan.ColumnStart, plan.RowStart, gridWidth, gridHeight);

                plan.GridColumnWidths = ReadGridColumnWidths(worksheet, plan.ColumnStart, gridWidth);

                shapesCollection = worksheet.Shapes;
                try
                {
                    plan.ShapeCount = Convert.ToInt32(((dynamic)shapesCollection).Count);
                }
                catch (Exception)
                {
                    plan.ShapeCount = 0;
                }

                if (!IsCurrentMinimapSession(session))
                {
                    return;
                }

                var anyText = HasAnyTrue(plan.TextMask);
                if (!anyText && plan.ShapeCount <= 0)
                {
                    PublishMinimapMap(session, BuildEmptyMap(requestId, plan.WorkbookKey, plan.SheetName));
                    ClearMinimapSession(session);
                    return;
                }

                session.Initialize(plan);

                window = _application?.ActiveWindow;
                if (window != null)
                {
                    var probe = new SheetMap { GridHeight = gridHeight, UsedFirstRow = plan.UsedFirstRow, UsedRowCount = plan.UsedRowCount };
                    PopulateViewport(window, probe);
                    session.Viewport = probe.Viewport;
                }

                // Publish a blank-but-correctly-sized map immediately so the old sheet's picture
                // clears and the viewport shows while colours fill in over the next ticks.
                PublishMinimapMap(session, BuildPartialMap(session));
                QueueNextMinimapSlice(session);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(StartMinimapSession), exception);
                ClearMinimapSession(session);
            }
            finally
            {
                TryReleaseComObject(window);
                TryReleaseComObject(shapesCollection);
                TryReleaseComObject(usedColumns);
                TryReleaseComObject(usedRows);
                TryReleaseComObject(usedRange);
                TryReleaseComObject(workbook);
                TryReleaseComObject(worksheet);
            }
        }

        private void QueueNextMinimapSlice(MinimapSamplingSession session)
        {
            ExcelAsyncUtil.QueueAsMacro(() => ProcessMinimapSlice(session));
        }

        private void ProcessMinimapSlice(MinimapSamplingSession session)
        {
            if (_disposed || !IsCurrentMinimapSession(session))
            {
                return;
            }

            if (session.IsCancellationRequested)
            {
                ClearMinimapSession(session);
                return;
            }

            var plan = session.Plan;
            Excel.Worksheet worksheet = null;
            Excel.Workbook workbook = null;
            object shapesCollection = null;
            try
            {
                worksheet = _application?.ActiveSheet as Excel.Worksheet;
                if (worksheet == null)
                {
                    ClearMinimapSession(session);
                    return;
                }

                workbook = worksheet.Parent as Excel.Workbook;

                // If the user switched sheet/workbook, abort — a newer session handles the new sheet.
                if (!string.Equals(ExcelWorkbookIdentity.ResolveKey(workbook), plan.WorkbookKey, StringComparison.Ordinal) ||
                    !string.Equals(worksheet.Name, plan.SheetName, StringComparison.Ordinal))
                {
                    ClearMinimapSession(session);
                    return;
                }

                // PHASE A — cell colours, bounded COM reads per tick.
                if (session.NextGridRow < plan.GridHeight)
                {
                    var reads = 0;
                    while (session.NextGridRow < plan.GridHeight && reads < MinimapMaxColorReadsPerSlice)
                    {
                        reads += SampleGridRowColors(worksheet, session, session.NextGridRow);
                        session.NextGridRow++;
                    }

                    if (!IsCurrentMinimapSession(session))
                    {
                        return;
                    }

                    PublishMinimapMap(session, BuildPartialMap(session));
                    QueueNextMinimapSlice(session);
                    return;
                }

                // PHASE B — shape colours, bounded shapes per tick.
                if (session.NextShapeIndex < plan.ShapeCount && session.ShapesProcessed < MinimapMaxShapes)
                {
                    shapesCollection = worksheet.Shapes;
                    var sliceLeaves = 0;
                    while (session.NextShapeIndex < plan.ShapeCount &&
                           sliceLeaves < MinimapMaxShapesPerSlice &&
                           session.ShapesProcessed < MinimapMaxShapes)
                    {
                        Excel.Shape shape = null;
                        try
                        {
                            shape = (Excel.Shape)((dynamic)shapesCollection).Item(session.NextShapeIndex + 1);
                            ProcessShapeForMap(shape, session, ref sliceLeaves);
                        }
                        catch (Exception exception)
                        {
                            ExcelInteropTrace.TraceComError(nameof(ProcessMinimapSlice), exception);
                        }
                        finally
                        {
                            TryReleaseComObject(shape);
                        }

                        session.NextShapeIndex++;
                    }

                    if (!IsCurrentMinimapSession(session))
                    {
                        return;
                    }

                    PublishMinimapMap(session, BuildPartialMap(session));

                    if (session.NextShapeIndex < plan.ShapeCount && session.ShapesProcessed < MinimapMaxShapes)
                    {
                        QueueNextMinimapSlice(session);
                        return;
                    }

                    ClearMinimapSession(session);
                    return;
                }

                // Nothing left to do.
                ClearMinimapSession(session);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ProcessMinimapSlice), exception);
                if (IsCurrentMinimapSession(session))
                {
                    PublishMinimapMap(session, BuildPartialMap(session));
                }

                ClearMinimapSession(session);
            }
            finally
            {
                TryReleaseComObject(shapesCollection);
                TryReleaseComObject(workbook);
                TryReleaseComObject(worksheet);
            }
        }

        private int SampleGridRowColors(Excel.Worksheet worksheet, MinimapSamplingSession session, int gy)
        {
            var plan = session.Plan;
            var gridWidth = plan.GridWidth;
            var rowBase = gy * gridWidth;
            var sheetRow = plan.RowStart[gy];
            var firstColumn = plan.ColumnStart[0];
            var usedColumns = Math.Max(1, plan.ColumnStart[gridWidth] - firstColumn);
            var reads = 0;

            for (var gx = 0; gx < gridWidth; gx++)
            {
                var index = rowBase + gx;
                if (!plan.TextMask[index])
                {
                    continue;
                }

                session.HasContent = true;

                if (session.ColorReads >= MinimapMaxColorReads)
                {
                    // Beyond the global read budget: mark as data with a neutral colour (no COM).
                    if (session.TextArgb[index] == 0)
                    {
                        session.TextArgb[index] = unchecked((int)0xFF333333);
                    }

                    continue;
                }

                ReadCellColorsFast(worksheet, sheetRow, plan.ColumnStart[gx], plan.GridColumnWidths[gx], out var fill, out var text, out var overflowColumns);
                session.FillArgb[index] = fill;
                session.TextArgb[index] = text;
                session.ColorReads++;
                reads++;

                if (overflowColumns > 1)
                {
                    var endColumn = plan.ColumnStart[gx] + overflowColumns - 1;
                    var endGridX = (int)((long)(endColumn - firstColumn) * gridWidth / usedColumns);
                    if (endGridX > gridWidth - 1)
                    {
                        endGridX = gridWidth - 1;
                    }

                    for (var nx = gx + 1; nx <= endGridX; nx++)
                    {
                        var spillIndex = rowBase + nx;
                        if (plan.TextMask[spillIndex])
                        {
                            break;
                        }

                        if (session.TextArgb[spillIndex] == 0)
                        {
                            session.TextArgb[spillIndex] = text;
                        }
                    }
                }
            }

            return reads;
        }

        private void ReadCellColorsFast(Excel.Worksheet worksheet, int row, int column, double columnWidth, out int fillArgb, out int textArgb, out int overflowColumns)
        {
            fillArgb = 0;
            textArgb = unchecked((int)0xFF000000);
            overflowColumns = 1;

            Excel.Range cell = null;
            Excel.Interior interior = null;
            Excel.Font font = null;
            try
            {
                cell = worksheet.Cells[row, column] as Excel.Range;
                if (cell == null)
                {
                    return;
                }

                interior = cell.Interior;
                if (interior != null)
                {
                    try
                    {
                        fillArgb = OleToArgb(Convert.ToInt32(interior.Color), treatWhiteAsNone: true);
                    }
                    catch (Exception)
                    {
                    }
                }

                font = cell.Font;
                if (font != null)
                {
                    try
                    {
                        textArgb = OleToArgb(Convert.ToInt32(font.Color), treatWhiteAsNone: false);
                    }
                    catch (Exception)
                    {
                    }
                }

                // Visible text width: only string values overflow; column width comes from the cached plan.
                try
                {
                    if (cell.Value2 is string text && text.Length > 0)
                    {
                        var width = columnWidth < 1 ? 1 : columnWidth;
                        overflowColumns = Math.Max(1, Math.Min(500, (int)Math.Ceiling(text.Length / width)));
                    }
                }
                catch (Exception)
                {
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadCellColorsFast), exception);
            }
            finally
            {
                TryReleaseComObject(font);
                TryReleaseComObject(interior);
                TryReleaseComObject(cell);
            }
        }

        private double[] ReadGridColumnWidths(Excel.Worksheet worksheet, int[] columnStart, int gridWidth)
        {
            var widths = new double[gridWidth];
            for (var gx = 0; gx < gridWidth; gx++)
            {
                var width = 8.43;
                Excel.Range column = null;
                try
                {
                    column = worksheet.Columns[columnStart[gx]] as Excel.Range;
                    if (column != null)
                    {
                        width = Convert.ToDouble(column.ColumnWidth);
                    }
                }
                catch (Exception)
                {
                }
                finally
                {
                    TryReleaseComObject(column);
                }

                widths[gx] = width < 1 ? 1 : width;
            }

            return widths;
        }

        private void ProcessShapeForMap(Excel.Shape shape, MinimapSamplingSession session, ref int sliceLeaves)
        {
            if (session.ShapesProcessed >= MinimapMaxShapes)
            {
                return;
            }

            object groupItems = null;
            try
            {
                if (IsGroupShape(shape))
                {
                    groupItems = ((dynamic)shape).GroupItems();
                    var childCount = Convert.ToInt32(((dynamic)groupItems).Count);
                    for (var i = 1; i <= childCount && session.ShapesProcessed < MinimapMaxShapes; i++)
                    {
                        Excel.Shape child = null;
                        try
                        {
                            child = (Excel.Shape)((dynamic)groupItems).Item(i);
                            ProcessShapeForMap(child, session, ref sliceLeaves);
                        }
                        finally
                        {
                            TryReleaseComObject(child);
                        }
                    }
                }
                else if (TryGetShapeCellRect(shape, out var rect))
                {
                    var argb = IsImageShape(shape) ? MinimapImageArgb : ReadShapeColor(shape);
                    var plan = session.Plan;
                    SheetMapBuilder.StampColorRect(session.ShapeArgb, rect, argb, plan.ColumnStart, plan.RowStart, plan.GridWidth, plan.GridHeight);
                    session.HasContent = true;
                    session.ShapesProcessed++;
                    sliceLeaves++;
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ProcessShapeForMap), exception);
            }
            finally
            {
                TryReleaseComObject(groupItems);
            }
        }

        private static SheetMap BuildPartialMap(MinimapSamplingSession session)
        {
            var plan = session.Plan;
            return new SheetMap
            {
                RequestId = session.RequestId,
                WorkbookKey = plan.WorkbookKey,
                SheetName = plan.SheetName,
                GridWidth = plan.GridWidth,
                GridHeight = plan.GridHeight,
                UsedFirstRow = plan.UsedFirstRow,
                UsedFirstColumn = plan.UsedFirstColumn,
                UsedRowCount = plan.UsedRowCount,
                UsedColumnCount = plan.UsedColumnCount,
                FillArgb = (int[])session.FillArgb.Clone(),
                TextArgb = (int[])session.TextArgb.Clone(),
                ShapeArgb = (int[])session.ShapeArgb.Clone(),
                Viewport = session.Viewport,
                DataTruncated = plan.DataTruncated,
                ShapesTruncated = session.ShapesProcessed >= MinimapMaxShapes,
                HasContent = true
            };
        }

        private static SheetMap BuildEmptyMap(long requestId, string workbookKey, string sheetName)
        {
            return new SheetMap
            {
                RequestId = requestId,
                WorkbookKey = workbookKey,
                SheetName = sheetName,
                GridWidth = 1,
                GridHeight = 1,
                HasContent = false
            };
        }

        private static void PublishMinimapMap(MinimapSamplingSession session, SheetMap map)
        {
            try
            {
                session.OnUpdate?.Invoke(map);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishMinimapMap), exception);
            }
        }

        private static bool HasAnyTrue(bool[] mask)
        {
            if (mask == null)
            {
                return false;
            }

            for (var i = 0; i < mask.Length; i++)
            {
                if (mask[i])
                {
                    return true;
                }
            }

            return false;
        }

        private sealed class MinimapScanPlan
        {
            public string WorkbookKey;
            public string SheetName;
            public int UsedFirstRow;
            public int UsedFirstColumn;
            public int UsedRowCount;
            public int UsedColumnCount;
            public int GridWidth;
            public int GridHeight;
            public int[] ColumnStart;
            public int[] RowStart;
            public bool[] TextMask;
            public double[] GridColumnWidths;
            public int ShapeCount;
            public bool DataTruncated;
        }

        private sealed class MinimapSamplingSession
        {
            public MinimapSamplingSession(long requestId, Action<SheetMap> onUpdate)
            {
                RequestId = requestId;
                OnUpdate = onUpdate;
            }

            public long RequestId { get; }
            public Action<SheetMap> OnUpdate { get; }
            public MinimapScanPlan Plan { get; private set; }
            public int[] FillArgb { get; private set; }
            public int[] TextArgb { get; private set; }
            public int[] ShapeArgb { get; private set; }
            public SheetMapViewport? Viewport { get; set; }
            public int NextGridRow;
            public int NextShapeIndex;
            public int ColorReads;
            public int ShapesProcessed;
            public bool HasContent;
            public volatile bool IsCancellationRequested;

            public void RequestCancel() => IsCancellationRequested = true;

            public void Initialize(MinimapScanPlan plan)
            {
                Plan = plan;
                var size = Math.Max(1, plan.GridWidth * plan.GridHeight);
                FillArgb = new int[size];
                TextArgb = new int[size];
                ShapeArgb = new int[size];
                NextGridRow = 0;
                NextShapeIndex = 0;
                ColorReads = 0;
                ShapesProcessed = 0;
                HasContent = false;
            }
        }

        /// <summary>
        /// Reads the active window's visible cell bounds (cheap — no UsedRange/Shapes scan) for
        /// live viewport-rectangle updates while the user scrolls.
        /// </summary>
        public void RequestActiveViewport(long requestId, Action<SheetViewportSample> onCompleted)
        {
            if (onCompleted == null)
            {
                return;
            }

            if (_disposed)
            {
                onCompleted(null);
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (_disposed)
                {
                    onCompleted(null);
                    return;
                }

                Excel.Worksheet worksheet = null;
                Excel.Workbook workbook = null;
                Excel.Window window = null;
                try
                {
                    worksheet = _application?.ActiveSheet as Excel.Worksheet;
                    window = _application?.ActiveWindow;
                    if (worksheet == null || window == null)
                    {
                        onCompleted(null);
                        return;
                    }

                    workbook = worksheet.Parent as Excel.Workbook;
                    var sample = new SheetViewportSample
                    {
                        RequestId = requestId,
                        WorkbookKey = ExcelWorkbookIdentity.ResolveKey(workbook),
                        SheetName = worksheet.Name
                    };
                    ReadVisibleRowBounds(window, sample);
                    onCompleted(sample);
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(RequestActiveViewport), exception);
                    onCompleted(null);
                }
                finally
                {
                    TryReleaseComObject(window);
                    TryReleaseComObject(workbook);
                    TryReleaseComObject(worksheet);
                }
            });
        }

        /// <summary>
        /// Scrolls the active window vertically so the target row is centered (keeps the current
        /// column), optionally selecting the cell in that row at the current column.
        /// </summary>
        public void ScrollToSheetRow(int row, bool select)
        {
            if (_disposed)
            {
                return;
            }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (_disposed)
                {
                    return;
                }

                Excel.Worksheet worksheet = null;
                Excel.Window window = null;
                Excel.Range visibleRange = null;
                Excel.Range visibleRows = null;
                Excel.Range activeCell = null;
                Excel.Range targetCell = null;
                try
                {
                    worksheet = _application?.ActiveSheet as Excel.Worksheet;
                    window = _application?.ActiveWindow;
                    if (worksheet == null || window == null)
                    {
                        return;
                    }

                    var targetRow = Math.Max(1, row);

                    var visibleRowSpan = 1;
                    try
                    {
                        visibleRange = window.VisibleRange;
                        if (visibleRange != null)
                        {
                            visibleRows = visibleRange.Rows;
                            visibleRowSpan = Math.Max(1, Convert.ToInt32(visibleRows.Count));
                        }
                    }
                    catch (Exception exception)
                    {
                        ExcelInteropTrace.TraceComError(nameof(ScrollToSheetRow), exception);
                    }

                    window.ScrollRow = Math.Max(1, targetRow - (visibleRowSpan / 2));

                    if (select)
                    {
                        var column = Math.Max(1, Convert.ToInt32(window.ScrollColumn));
                        activeCell = GetWindowActiveCell(window);
                        if (activeCell != null)
                        {
                            try
                            {
                                column = Math.Max(1, Convert.ToInt32(activeCell.Column));
                            }
                            catch (Exception)
                            {
                            }
                        }

                        targetCell = worksheet.Cells[targetRow, column] as Excel.Range;
                        targetCell?.Select();
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ScrollToSheetRow), exception);
                }
                finally
                {
                    TryReleaseComObject(targetCell);
                    TryReleaseComObject(activeCell);
                    TryReleaseComObject(visibleRows);
                    TryReleaseComObject(visibleRange);
                    TryReleaseComObject(window);
                    TryReleaseComObject(worksheet);
                }
            });
        }

        private static void ReadVisibleRowBounds(Excel.Window window, SheetViewportSample sample)
        {
            Excel.Range visibleRange = null;
            Excel.Range rows = null;
            try
            {
                visibleRange = window.VisibleRange;
                if (visibleRange == null)
                {
                    return;
                }

                rows = visibleRange.Rows;
                sample.FirstRow = Convert.ToInt32(visibleRange.Row);
                sample.RowCount = Convert.ToInt32(rows.Count);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadVisibleRowBounds), exception);
            }
            finally
            {
                TryReleaseComObject(rows);
                TryReleaseComObject(visibleRange);
            }
        }

        private void PopulateViewport(Excel.Window window, SheetMap map)
        {
            Excel.Range visibleRange = null;
            Excel.Range rows = null;
            try
            {
                visibleRange = window.VisibleRange;
                if (visibleRange == null)
                {
                    return;
                }

                rows = visibleRange.Rows;
                var firstRow = Convert.ToInt32(visibleRange.Row);
                var rowCount = Convert.ToInt32(rows.Count);
                if (rowCount > 0)
                {
                    map.Viewport = SheetMapBuilder.ProjectViewport(map, firstRow, rowCount);
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PopulateViewport), exception);
            }
            finally
            {
                TryReleaseComObject(rows);
                TryReleaseComObject(visibleRange);
            }
        }

        private static int OleToArgb(int ole, bool treatWhiteAsNone)
        {
            if (ole < 0)
            {
                return 0;
            }

            var r = ole & 0xFF;
            var g = (ole >> 8) & 0xFF;
            var b = (ole >> 16) & 0xFF;

            if (treatWhiteAsNone && r >= 250 && g >= 250 && b >= 250)
            {
                return 0;
            }

            return unchecked((int)(0xFF000000u | (uint)(r << 16) | (uint)(g << 8) | (uint)b));
        }

        private static void CollectSpecialCellRects(
            Excel.Range usedRange,
            Excel.XlCellType cellType,
            List<SheetRegionRect> into,
            int maxAreas,
            ref bool truncated)
        {
            Excel.Range special = null;
            Excel.Areas areas = null;
            try
            {
                special = usedRange.SpecialCells(cellType);
                if (special == null)
                {
                    return;
                }

                areas = special.Areas;
                var areaCount = areas.Count;
                for (var index = 1; index <= areaCount; index++)
                {
                    if (into.Count >= maxAreas)
                    {
                        truncated = true;
                        break;
                    }

                    Excel.Range area = null;
                    Excel.Range rows = null;
                    Excel.Range columns = null;
                    try
                    {
                        area = areas[index];
                        rows = area.Rows;
                        columns = area.Columns;
                        into.Add(new SheetRegionRect(
                            Convert.ToInt32(area.Row),
                            Convert.ToInt32(area.Column),
                            Convert.ToInt32(rows.Count),
                            Convert.ToInt32(columns.Count)));
                    }
                    finally
                    {
                        TryReleaseComObject(columns);
                        TryReleaseComObject(rows);
                        TryReleaseComObject(area);
                    }
                }
            }
            catch (Exception)
            {
                // SpecialCells throws a COMException when no matching cells exist — treat as empty.
            }
            finally
            {
                TryReleaseComObject(areas);
                TryReleaseComObject(special);
            }
        }

        private static int ReadShapeColor(Excel.Shape shape)
        {
            object fill = null;
            object foreColor = null;
            try
            {
                fill = ((dynamic)shape).Fill;
                foreColor = ((dynamic)fill).ForeColor;
                return OleToArgb(Convert.ToInt32(((dynamic)foreColor).RGB), treatWhiteAsNone: false);
            }
            catch (Exception)
            {
                return unchecked((int)0xFF9AA0A6);
            }
            finally
            {
                TryReleaseComObject(foreColor);
                TryReleaseComObject(fill);
            }
        }

        private static bool TryGetShapeCellRect(Excel.Shape shape, out SheetRegionRect rect)
        {
            rect = default;
            Excel.Range topLeft = null;
            Excel.Range bottomRight = null;
            try
            {
                topLeft = ((dynamic)shape).TopLeftCell as Excel.Range;
                bottomRight = ((dynamic)shape).BottomRightCell as Excel.Range;
                if (topLeft == null || bottomRight == null)
                {
                    return false;
                }

                var firstRow = Convert.ToInt32(topLeft.Row);
                var firstColumn = Convert.ToInt32(topLeft.Column);
                var lastRow = Convert.ToInt32(bottomRight.Row);
                var lastColumn = Convert.ToInt32(bottomRight.Column);

                rect = new SheetRegionRect(
                    Math.Min(firstRow, lastRow),
                    Math.Min(firstColumn, lastColumn),
                    Math.Abs(lastRow - firstRow) + 1,
                    Math.Abs(lastColumn - firstColumn) + 1);
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryGetShapeCellRect), exception);
                return false;
            }
            finally
            {
                TryReleaseComObject(bottomRight);
                TryReleaseComObject(topLeft);
            }
        }

        public void CopySelectionReferenceText()
        {
            Excel.Worksheet worksheet = null;
            Excel.Range selection = null;
            Excel.Areas areas = null;
            try
            {
                worksheet = _application?.ActiveSheet as Excel.Worksheet;
                selection = _application?.Selection as Excel.Range;
                if (worksheet == null || selection == null)
                {
                    return;
                }

                var firstRow = int.MaxValue;
                var lastRow = 0;
                areas = selection.Areas;
                var areaCount = areas.Count;
                for (var index = 1; index <= areaCount; index++)
                {
                    Excel.Range area = null;
                    Excel.Range rows = null;
                    try
                    {
                        area = areas[index];
                        rows = area.Rows;
                        var top = area.Row;
                        var bottom = top + rows.Count - 1;
                        if (top < firstRow)
                        {
                            firstRow = top;
                        }

                        if (bottom > lastRow)
                        {
                            lastRow = bottom;
                        }
                    }
                    finally
                    {
                        TryReleaseComObject(rows);
                        TryReleaseComObject(area);
                    }
                }

                if (lastRow == 0)
                {
                    return;
                }

                var lineText = firstRow == lastRow
                    ? $"line {firstRow}"
                    : $"line {firstRow}~{lastRow}";
                var text = $"Ở sheet [{worksheet.Name}], {lineText}";
                ClipboardHelper.SetText(text);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(CopySelectionReferenceText), exception);
            }
            finally
            {
                TryReleaseComObject(areas);
                TryReleaseComObject(selection);
                TryReleaseComObject(worksheet);
            }
        }

        public void UndoLastShapeTextFit()
        {
            if (_disposed)
            {
                return;
            }

            var undoState = ConsumeShapeTextFitUndoState();
            if (undoState == null || undoState.Snapshots.Count == 0)
            {
                return;
            }

            var failedPaths = new List<string>();
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            try
            {
                workbook = FindWorkbookByKey(undoState.WorkbookKey);
                if (workbook == null)
                {
                    System.Windows.Forms.MessageBox.Show(
                        "The workbook for the last fit operation is no longer open, so the resize cannot be undone.",
                        "XL Hub",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                worksheet = FindSheet(workbook, undoState.SheetName) as Excel.Worksheet;
                if (worksheet == null)
                {
                    System.Windows.Forms.MessageBox.Show(
                        $"Sheet '{undoState.SheetName}' is no longer available, so the resize cannot be undone.",
                        "XL Hub",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                foreach (var snapshot in undoState.Snapshots)
                {
                    if (!TryRestoreShapeTextFitSnapshot(worksheet, snapshot))
                    {
                        failedPaths.Add(snapshot.DisplayPath);
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(UndoLastShapeTextFit), exception);
                System.Windows.Forms.MessageBox.Show(
                    $"Unable to undo the last shape text fit.\r\n{exception.Message}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
                return;
            }
            finally
            {
                TryReleaseComObject(worksheet);
                TryReleaseComObject(workbook);
            }

            if (failedPaths.Count > 0)
            {
                var failedList = string.Join("\r\n- ", failedPaths.Take(8));
                var moreSuffix = failedPaths.Count > 8
                    ? $"\r\n- ... and {failedPaths.Count - 8} more"
                    : string.Empty;
                System.Windows.Forms.MessageBox.Show(
                    $"The undo finished with some unresolved shapes:\r\n- {failedList}{moreSuffix}",
                    "XL Hub",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            ClearShapeTextFitUndoState();
            ClearVersionHighlightUndoState();
            _paneStateService.StateChanged -= OnPaneStateChanged;
            _workbookShortcutHookService.Dispose();
            UpdateNativeSheetMetadataWatcherState(isPaneVisible: false, queueImmediateCheck: false);
            _nativeSheetMetadataWatcher.Dispose();
            DetachEvents();
        }

        private void AttachEvents()
        {
            _applicationEvents.WorkbookOpen += OnWorkbookOpen;
            _applicationEvents.NewWorkbook += OnNewWorkbook;
            _applicationEvents.WorkbookBeforeClose += OnWorkbookBeforeClose;
            _applicationEvents.WorkbookActivate += OnWorkbookActivate;
            _applicationEvents.WorkbookAfterSave += OnWorkbookAfterSave;
            _applicationEvents.SheetBeforeDelete += OnSheetBeforeDelete;
            _applicationEvents.SheetActivate += OnSheetActivate;
            _applicationEvents.SheetDeactivate += OnSheetDeactivate;
            _applicationEvents.WorkbookNewSheet += OnWorkbookNewSheet;
            _applicationEvents.WindowActivate += OnWindowActivate;
            _applicationEvents.WindowResize += OnWindowResize;
            _applicationEvents.SheetChange += OnSheetChange;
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
                _applicationEvents.SheetBeforeDelete -= OnSheetBeforeDelete;
                _applicationEvents.SheetActivate -= OnSheetActivate;
                _applicationEvents.SheetDeactivate -= OnSheetDeactivate;
                _applicationEvents.WorkbookNewSheet -= OnWorkbookNewSheet;
                _applicationEvents.WindowActivate -= OnWindowActivate;
                _applicationEvents.WindowResize -= OnWindowResize;
                _applicationEvents.SheetChange -= OnSheetChange;
            }
            catch (Exception)
            {
            }
        }

        private static void PublishSearchUpdateWhenDisposed(Action<SearchExecutionUpdate> onUpdate)
        {
            if (onUpdate == null)
            {
                return;
            }

            try
            {
                onUpdate(
                    new SearchExecutionUpdate(
                        0,
                        SearchExecutionPhase.Failed,
                        Array.Empty<SearchResultItem>(),
                        0,
                        "Search service is no longer available."));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishSearchUpdateWhenDisposed), exception);
            }
        }

        private static void PublishReplaceAllUpdateWhenDisposed(Action<ReplaceAllExecutionUpdate> onUpdate)
        {
            if (onUpdate == null)
            {
                return;
            }

            try
            {
                onUpdate(
                    new ReplaceAllExecutionUpdate(
                        ReplaceAllExecutionPhase.Failed,
                        0,
                        "Replace All service is no longer available."));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishReplaceAllUpdateWhenDisposed), exception);
            }
        }

        private static void PublishSearchActivationCompletionWhenUnavailable(
            SearchActivationRequest request,
            Action<SearchActivationCompletion> onCompleted)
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
                        SearchActivationStatus.Failed,
                        new InvalidOperationException("Search activation service is no longer available.")));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(
                    nameof(PublishSearchActivationCompletionWhenUnavailable),
                    exception);
            }
        }

        private static void PublishCellActivationCompletion(
            Action<CellActivationCompletion> onCompleted,
            CellActivationCompletion completion)
        {
            if (onCompleted == null)
            {
                return;
            }

            try
            {
                onCompleted(completion ?? new CellActivationCompletion(false));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PublishCellActivationCompletion), exception);
            }
        }

        private static IReadOnlyList<WorkbookItem> ApplyWorkbookOrder(
            IReadOnlyList<WorkbookItem> items,
            IReadOnlyList<string> savedOrder)
        {
            var source = items ?? Array.Empty<WorkbookItem>();
            if (savedOrder == null || savedOrder.Count == 0)
            {
                return source;
            }

            var orderIndexByKey = savedOrder
                .Where(key => !string.IsNullOrWhiteSpace(key))
                .Select((key, index) => new
                {
                    Key = ExcelWorkbookIdentity.NormalizeKey(key),
                    Index = index
                })
                .GroupBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => group.First().Index,
                    StringComparer.OrdinalIgnoreCase);

            return source
                .Select((item, index) => new
                {
                    Item = item,
                    OriginalIndex = index,
                    OrderIndex = orderIndexByKey.TryGetValue(
                        ExcelWorkbookIdentity.NormalizeKey(item.Key),
                        out var orderIndex)
                        ? orderIndex
                        : int.MaxValue
                })
                .OrderBy(item => item.OrderIndex)
                .ThenBy(item => item.OriginalIndex)
                .Select(item => item.Item)
                .ToList();
        }

        private static IReadOnlyList<WorkbookItem> GetShortcutCandidates(
            IReadOnlyList<WorkbookItem> ordered,
            WorkbookMonitorMode mode,
            int? activeWindowHandle)
        {
            var source = ordered ?? Array.Empty<WorkbookItem>();
            if (mode == WorkbookMonitorMode.All || !activeWindowHandle.HasValue)
            {
                return source;
            }

            var activeMonitor = MonitorHelper.GetMonitorDeviceName(activeWindowHandle.Value);
            if (string.IsNullOrWhiteSpace(activeMonitor))
            {
                return source;
            }

            if (mode == WorkbookMonitorMode.CurrentMonitorOnly)
            {
                return source
                    .Where(workbook =>
                        (workbook.WindowHandles ?? Array.Empty<int>()).Any(handle =>
                            string.Equals(
                                MonitorHelper.GetMonitorDeviceName(handle),
                                activeMonitor,
                                StringComparison.OrdinalIgnoreCase)))
                    .ToList();
            }

            var activeWorkbook = source.FirstOrDefault(workbook => workbook.IsActive);
            if (activeWorkbook?.WindowHandle == null)
            {
                return source;
            }

            var groupMonitor = MonitorHelper.GetMonitorDeviceName(activeWorkbook.WindowHandle.Value);
            if (string.IsNullOrWhiteSpace(groupMonitor))
            {
                return source;
            }

            return source
                .Where(workbook =>
                    workbook.WindowHandle.HasValue &&
                    string.Equals(
                        MonitorHelper.GetMonitorDeviceName(workbook.WindowHandle.Value),
                        groupMonitor,
                        StringComparison.OrdinalIgnoreCase))
                .ToList();
        }

        private static int? ResolveWindowOnMonitor(WorkbookItem workbook, int? sourceWindowHandle)
        {
            if (workbook == null)
            {
                return null;
            }

            if (sourceWindowHandle.HasValue)
            {
                var sourceMonitor = MonitorHelper.GetMonitorDeviceName(sourceWindowHandle.Value);
                if (!string.IsNullOrWhiteSpace(sourceMonitor))
                {
                    var matchingWindowHandle = (workbook.WindowHandles ?? Array.Empty<int>())
                        .FirstOrDefault(handle =>
                            string.Equals(
                                MonitorHelper.GetMonitorDeviceName(handle),
                                sourceMonitor,
                                StringComparison.OrdinalIgnoreCase));
                    if (matchingWindowHandle != 0)
                    {
                        return matchingWindowHandle;
                    }
                }
            }

            if (workbook.WindowHandle.HasValue)
            {
                return workbook.WindowHandle.Value;
            }

            var firstWindowHandle = (workbook.WindowHandles ?? Array.Empty<int>()).FirstOrDefault();
            return firstWindowHandle == 0
                ? (int?)null
                : firstWindowHandle;
        }

        private bool TryCaptureWorkbookPosition(string workbookKey, out WorkbookSyncPosition position)
        {
            position = default;

            try
            {
                var workbook = FindWorkbookByKey(workbookKey);
                if (workbook == null)
                {
                    return false;
                }

                var window = FindWorkbookWindow(workbook, null);
                if (window == null)
                {
                    return false;
                }

                var sheet = workbook.ActiveSheet as Excel.Worksheet;
                if (sheet == null)
                {
                    return false;
                }

                var sheetIndex = 1;
                for (var index = 1; index <= workbook.Worksheets.Count; index++)
                {
                    var candidate = workbook.Worksheets[index] as Excel.Worksheet;
                    if (candidate != null &&
                        string.Equals(candidate.Name, sheet.Name, StringComparison.Ordinal))
                    {
                        sheetIndex = index;
                        break;
                    }
                }

                var activeCell = GetWindowActiveCell(window);
                position = new WorkbookSyncPosition
                {
                    SheetIndex = sheetIndex,
                    ScrollRow = Math.Max(1, Convert.ToInt32(window.ScrollRow)),
                    ScrollColumn = Math.Max(1, Convert.ToInt32(window.ScrollColumn)),
                    ActiveRow = Math.Max(1, Convert.ToInt32(activeCell?.Row ?? 1)),
                    ActiveColumn = Math.Max(1, Convert.ToInt32(activeCell?.Column ?? 1))
                };
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryCaptureWorkbookPosition), exception);
                return false;
            }
        }

        private void TryApplyWorkbookPositionForActivation(
            string workbookKey,
            int? expectedWindowHandle,
            WorkbookSyncPosition position,
            int requestVersion)
        {
            if (_disposed ||
                requestVersion != Volatile.Read(ref _workbookSyncActivationVersion) ||
                !IsActiveWorkbookWindow(workbookKey, expectedWindowHandle))
            {
                return;
            }

            Interlocked.Increment(ref _workbookSyncApplyDepth);
            try
            {
                if (requestVersion != Volatile.Read(ref _workbookSyncActivationVersion) ||
                    !IsActiveWorkbookWindow(workbookKey, expectedWindowHandle))
                {
                    return;
                }

                TryApplyWorkbookPosition(workbookKey, expectedWindowHandle, position);
            }
            finally
            {
                Interlocked.Decrement(ref _workbookSyncApplyDepth);
            }
        }

        private void TryApplyWorkbookPosition(
            string workbookKey,
            int? expectedWindowHandle,
            WorkbookSyncPosition position)
        {
            try
            {
                var workbook = FindWorkbookByKey(workbookKey);
                if (workbook == null)
                {
                    return;
                }

                var activeWindowHandle = ReadActiveWindowHandle();
                var targetWindowHandle = expectedWindowHandle ?? activeWindowHandle;
                var window = FindWorkbookWindow(workbook, targetWindowHandle);
                if (window == null)
                {
                    return;
                }

                if (targetWindowHandle.HasValue &&
                    ReadWindowHandle(window) != targetWindowHandle.Value)
                {
                    return;
                }

                var worksheetCount = Convert.ToInt32(workbook.Worksheets.Count);
                if (position.SheetIndex >= 1 && position.SheetIndex <= worksheetCount)
                {
                    var targetSheet = workbook.Worksheets[position.SheetIndex] as Excel.Worksheet;
                    var currentSheet = workbook.ActiveSheet as Excel.Worksheet;
                    if (targetSheet != null &&
                        (currentSheet == null ||
                         !string.Equals(currentSheet.Name, targetSheet.Name, StringComparison.Ordinal)))
                    {
                        targetSheet.Activate();
                    }
                }

                if (!IsActiveWorkbookWindow(workbookKey, expectedWindowHandle))
                {
                    return;
                }

                var scrollRow = Math.Max(1, position.ScrollRow);
                var scrollColumn = Math.Max(1, position.ScrollColumn);
                if (Math.Max(1, Convert.ToInt32(window.ScrollRow)) != scrollRow)
                {
                    window.ScrollRow = scrollRow;
                }

                if (Math.Max(1, Convert.ToInt32(window.ScrollColumn)) != scrollColumn)
                {
                    window.ScrollColumn = scrollColumn;
                }

                if (!IsActiveWorkbookWindow(workbookKey, expectedWindowHandle))
                {
                    return;
                }

                if (workbook.ActiveSheet is Excel.Worksheet activeSheet)
                {
                    var row = Math.Max(1, position.ActiveRow);
                    var column = Math.Max(1, position.ActiveColumn);
                    var activeCell = GetWindowActiveCell(window);
                    if (Convert.ToInt32(activeCell?.Row ?? 0) != row ||
                        Convert.ToInt32(activeCell?.Column ?? 0) != column)
                    {
                        ((Excel.Range)activeSheet.Cells[row, column]).Select();
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryApplyWorkbookPosition), exception);
            }
        }

        private bool IsActiveWorkbookWindow(string workbookKey, int? expectedWindowHandle)
        {
            if (string.IsNullOrWhiteSpace(workbookKey))
            {
                return false;
            }

            try
            {
                var activeWorkbookKey = ExcelWorkbookIdentity.ResolveKey(_application?.ActiveWorkbook);
                if (!ExcelWorkbookIdentity.EqualsKey(activeWorkbookKey, workbookKey))
                {
                    return false;
                }

                if (!expectedWindowHandle.HasValue)
                {
                    return true;
                }

                var activeWindowHandle = ReadActiveWindowHandle();
                return activeWindowHandle.HasValue &&
                       activeWindowHandle.Value == expectedWindowHandle.Value;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(IsActiveWorkbookWindow), exception);
                return false;
            }
        }

        private static Excel.Range GetWindowActiveCell(Excel.Window window)
        {
            try
            {
                return (window as dynamic)?.ActiveCell as Excel.Range;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetWindowActiveCell), exception);
                return null;
            }
        }

        private Excel.Workbook GetActiveWorkbookForNavigation()
        {
            try
            {
                var workbook = _application?.ActiveWorkbook;
                if (workbook == null ||
                    workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }

                return workbook;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetActiveWorkbookForNavigation), exception);
                return null;
            }
        }

        private bool TryGetActiveCellPosition(out int rowNumber, out int columnNumber)
        {
            rowNumber = 0;
            columnNumber = 0;

            try
            {
                var workbook = GetActiveWorkbookForNavigation();
                if (workbook == null ||
                    !(_application?.ActiveCell is Excel.Range activeCell))
                {
                    return false;
                }

                rowNumber = Math.Max(1, Convert.ToInt32(activeCell.Row));
                columnNumber = Math.Max(1, Convert.ToInt32(activeCell.Column));
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryGetActiveCellPosition), exception);
                rowNumber = 0;
                columnNumber = 0;
                return false;
            }
        }

        private bool TryNavigateToTarget(Excel.Workbook workbook, GoToTarget target, out string error)
        {
            error = null;
            if (workbook == null)
            {
                error = "No valid Excel workbook is active.";
                return false;
            }

            if (target == null)
            {
                error = "Invalid Go To target.";
                return false;
            }

            if (!TryResolveTargetColumn(target, out var targetColumn, out error))
            {
                return false;
            }

            if (target.RowNumber < 1 || target.RowNumber > GoToParser.MaxExcelRow)
            {
                error = $"Row number must be between 1 and {GoToParser.MaxExcelRow}.";
                return false;
            }

            if (targetColumn < 1 || targetColumn > GoToParser.MaxExcelColumn)
            {
                error = $"Column number must be between 1 and {GoToParser.MaxExcelColumn}.";
                return false;
            }

            try
            {
                var workbookKey = ExcelWorkbookIdentity.ResolveKey(workbook);
                if (string.IsNullOrWhiteSpace(workbookKey))
                {
                    error = "Unable to determine the active workbook.";
                    return false;
                }

                ActivateWorkbookIfNeeded(workbook, workbookKey);

                var targetSheetObject = string.IsNullOrWhiteSpace(target.SheetName)
                    ? workbook.ActiveSheet
                    : FindSheet(workbook, target.SheetName);
                if (!(targetSheetObject is Excel.Worksheet targetWorksheet))
                {
                    error = string.IsNullOrWhiteSpace(target.SheetName)
                        ? "The current sheet does not support Go To."
                        : $"Worksheet \"{target.SheetName}\" not found in the active workbook.";
                    return false;
                }

                targetWorksheet.Activate();

                var targetCell = targetWorksheet.Cells[target.RowNumber, targetColumn] as Excel.Range;
                if (targetCell == null)
                {
                    error = "Unable to determine the target cell.";
                    return false;
                }

                targetCell.Select();
                return true;
            }
            catch (COMException exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryNavigateToTarget), exception);
                error = "Excel cannot navigate to this location.";
                return false;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryNavigateToTarget), exception);
                error = "An error occurred while performing Go To.";
                return false;
            }
        }

        private bool TryResolveTargetColumn(GoToTarget target, out int targetColumn, out string error)
        {
            targetColumn = 0;
            error = null;

            if (target == null)
            {
                error = "Invalid Go To target.";
                return false;
            }

            if (target.UsesActiveColumn)
            {
                if (!TryGetActiveCellPosition(out _, out targetColumn))
                {
                    error = "Unable to determine the current active column.";
                    return false;
                }

                return true;
            }

            if (!target.ColumnNumber.HasValue)
            {
                error = "Missing target column information.";
                return false;
            }

            targetColumn = target.ColumnNumber.Value;
            return true;
        }

        private void ActivateWorkbookIfNeeded(
            Excel.Workbook workbook,
            string workbookKey,
            int? targetWindowHandle = null)
        {
            if (workbook == null || string.IsNullOrWhiteSpace(workbookKey))
            {
                return;
            }

            var targetWindow = FindWorkbookWindow(workbook, targetWindowHandle);
            var resolvedWindowHandle = targetWindowHandle ?? ReadWindowHandle(targetWindow);
            RestoreWorkbookWindow(targetWindow, resolvedWindowHandle);

            var activeWorkbookKey = ExcelWorkbookIdentity.ResolveKey(_application?.ActiveWorkbook);
            var activeWindowHandle = ReadActiveWindowHandle();
            var shouldActivateTargetWindow =
                targetWindow != null &&
                (!ExcelWorkbookIdentity.EqualsKey(activeWorkbookKey, workbookKey) ||
                 (resolvedWindowHandle.HasValue && activeWindowHandle != resolvedWindowHandle));

            if (shouldActivateTargetWindow)
            {
                ExcelInteropTrace.TraceDebug(
                    $"Activating workbook window from panel. active='{activeWorkbookKey ?? "<none>"}', target='{workbookKey}', hwnd={resolvedWindowHandle?.ToString() ?? "<none>"}.");
                targetWindow.Activate();
            }
            else if (!ExcelWorkbookIdentity.EqualsKey(activeWorkbookKey, workbookKey))
            {
                ExcelInteropTrace.TraceDebug(
                    $"Activating workbook from panel. active='{activeWorkbookKey ?? "<none>"}', target='{workbookKey}'.");
                workbook.Activate();
            }

            if (resolvedWindowHandle.HasValue)
            {
                SetForegroundWindow(new IntPtr(resolvedWindowHandle.Value));
            }
        }

        private Excel.Window FindWorkbookWindow(Excel.Workbook workbook, int? targetWindowHandle)
        {
            if (workbook == null)
            {
                return null;
            }

            try
            {
                dynamic windows = workbook.Windows;
                var count = Convert.ToInt32(windows.Count);
                Excel.Window fallbackWindow = null;

                for (var index = 1; index <= count; index++)
                {
                    Excel.Window window = windows[index];
                    if (fallbackWindow == null)
                    {
                        fallbackWindow = window;
                    }

                    if (targetWindowHandle.HasValue &&
                        ReadWindowHandle(window) == targetWindowHandle.Value)
                    {
                        return window;
                    }
                }

                return fallbackWindow;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(FindWorkbookWindow), exception);
                return null;
            }
        }

        private static int? ReadWindowHandle(Excel.Window window)
        {
            try
            {
                return window == null
                    ? null
                    : (int?)Convert.ToInt32(window.Hwnd);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadWindowHandle), exception);
                return null;
            }
        }

        private int? ReadActiveWindowHandle()
        {
            try
            {
                return _application?.ActiveWindow == null
                    ? null
                    : (int?)Convert.ToInt32(_application.ActiveWindow.Hwnd);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadActiveWindowHandle), exception);
                return null;
            }
        }

        private static void RestoreWorkbookWindow(Excel.Window window, int? windowHandle)
        {
            try
            {
                if (window?.WindowState == Excel.XlWindowState.xlMinimized)
                {
                    window.WindowState = Excel.XlWindowState.xlNormal;
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(RestoreWorkbookWindow), exception);
            }

            if (!windowHandle.HasValue)
            {
                return;
            }

            var hwnd = new IntPtr(windowHandle.Value);
            if (IsIconic(hwnd))
            {
                ShowWindow(hwnd, ShowWindowRestore);
            }
        }

        private Excel.Workbook FindWorkbookByKey(string workbookKey)
        {
            if (_application == null || string.IsNullOrWhiteSpace(workbookKey))
            {
                return null;
            }

            foreach (Excel.Workbook workbook in _application.Workbooks)
            {
                try
                {
                    if (ExcelWorkbookIdentity.EqualsKey(
                            ExcelWorkbookIdentity.ResolveKey(workbook),
                            workbookKey))
                    {
                        return workbook;
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(FindWorkbookByKey), exception);
                }
            }

            ExcelInteropTrace.TraceDebug(
                $"FindWorkbookByKey did not find workbook for key '{workbookKey ?? "<null>"}'.");
            return null;
        }

        private object FindSheet(Excel.Workbook workbook, string sheetName, int sheetIndex = 0)
        {
            if (workbook == null)
            {
                return null;
            }

            if (!string.IsNullOrWhiteSpace(sheetName))
            {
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
                        ExcelInteropTrace.TraceComError(nameof(FindSheet), exception);
                    }
                }
            }

            if (sheetIndex <= 0)
            {
                return null;
            }

            try
            {
                var sheets = workbook.Sheets;
                return sheetIndex <= sheets.Count
                    ? sheets[sheetIndex]
                    : null;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(FindSheet), exception);
                return null;
            }
        }

        private void OnPaneStateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (e.ChangeKind == PaneStateChangeKind.WorkbookShortcutKeys)
            {
                UpdateWorkbookShortcutHook();
                return;
            }

            if (e.ChangeKind != PaneStateChangeKind.PaneVisibility)
            {
                return;
            }

            var isPaneVisible = _paneStateService.CurrentState.IsPaneVisible;
            UpdateNativeSheetMetadataWatcherState(isPaneVisible, queueImmediateCheck: isPaneVisible);
        }

        private void UpdateWorkbookShortcutHook()
        {
            var state = _paneStateService.CurrentState;
            _workbookShortcutHookService.UpdateShortcuts(
                state.NextWorkbookKey ?? PaneState.DefaultNextWorkbookKey,
                state.PrevWorkbookKey ?? PaneState.DefaultPrevWorkbookKey,
                state.LinkedWorkbookKey ?? PaneState.DefaultLinkedWorkbookKey,
                state.GoToShortcutKey ?? PaneState.DefaultGoToShortcutKey,
                state.SearchShortcutKey ?? PaneState.DefaultSearchShortcutKey,
                state.FitShapeTextShortcutKey ?? PaneState.DefaultFitShapeTextShortcutKey,
                state.HubPanelShortcutKey ?? PaneState.DefaultHubPanelShortcutKey,
                state.NavigatorTabShortcutKey ?? PaneState.DefaultNavigatorTabShortcutKey,
                state.VisualBookmarkShortcutKey ?? PaneState.DefaultVisualBookmarkShortcutKey);
        }

        private void UpdateNativeSheetMetadataWatcherState(bool isPaneVisible, bool queueImmediateCheck)
        {
            lock (_nativeSheetMetadataSync)
            {
                if (_disposed)
                {
                    return;
                }

                _nativeSheetMetadataWatcher.Change(
                    isPaneVisible ? NativeSheetMetadataWatcherIntervalMilliseconds : Timeout.Infinite,
                    isPaneVisible ? NativeSheetMetadataWatcherIntervalMilliseconds : Timeout.Infinite);

                if (!isPaneVisible)
                {
                    _nativeSheetMetadataWatchQueued = false;
                }
            }

            if (isPaneVisible && queueImmediateCheck)
            {
                QueueNativeSheetMetadataCheck();
            }
        }

        private void OnNativeSheetMetadataWatcherTick(object state)
        {
            QueueNativeSheetMetadataCheck();
        }

        private void QueueNativeSheetMetadataCheck()
        {
            lock (_nativeSheetMetadataSync)
            {
                if (_disposed ||
                    !_paneStateService.CurrentState.IsPaneVisible ||
                    _nativeSheetMetadataWatchQueued)
                {
                    return;
                }

                _nativeSheetMetadataWatchQueued = true;
            }

            ExcelAsyncUtil.QueueAsMacro(ProcessNativeSheetMetadataCheck);
        }

        private void ProcessNativeSheetMetadataCheck()
        {
            lock (_nativeSheetMetadataSync)
            {
                _nativeSheetMetadataWatchQueued = false;
            }

            if (_disposed || !_paneStateService.CurrentState.IsPaneVisible)
            {
                return;
            }

            var currentMetadata = CaptureActiveWorkbookMetadata();
            var currentWindowMonitors = CaptureWorkbookWindowMonitorSignatures();
            var invalidation = DetermineCatalogInvalidation(currentMetadata, currentWindowMonitors);
            if (invalidation == CatalogInvalidation.None)
            {
                UpdateNativeSheetMetadataBaseline(currentMetadata, currentWindowMonitors);
                CheckSyncGroupMonitorViolations(currentWindowMonitors);
                return;
            }

            ExcelInteropTrace.TraceDebug(
                $"Detected native sheet metadata change. invalidation={invalidation}");
            CheckSyncGroupMonitorViolations(currentWindowMonitors);
            InvalidateCatalog(invalidation);
        }

        private ActiveWorkbookMetadataSignature CaptureActiveWorkbookMetadata()
        {
            Excel.Workbook workbook = null;
            Excel.Sheets sheetsCollection = null;
            try
            {
                workbook = _application?.ActiveWorkbook;
                if (workbook == null ||
                    workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                {
                    return ActiveWorkbookMetadataSignature.Empty;
                }

                var workbookName = workbook.Name;
                var workbookKey = ExcelWorkbookIdentity.ResolveKey(workbook);
                var activeSheetName = GetActiveSheetNameSafe();
                var sheets = new List<SheetMetadataSignature>();

                sheetsCollection = workbook.Sheets;
                var sheetCount = sheetsCollection.Count;
                for (var index = 1; index <= sheetCount; index++)
                {
                    object sheetObject = null;
                    try
                    {
                        sheetObject = sheetsCollection[index];
                        var sheetMetadata = CreateSheetMetadataSignature(sheetObject, index);
                        if (sheetMetadata != null)
                        {
                            sheets.Add(sheetMetadata);
                        }
                    }
                    finally
                    {
                        TryReleaseComObject(sheetObject);
                    }
                }

                return new ActiveWorkbookMetadataSignature(
                    workbookName,
                    workbookKey,
                    activeSheetName,
                    sheets);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(CaptureActiveWorkbookMetadata), exception);
                return ActiveWorkbookMetadataSignature.Empty;
            }
            finally
            {
                TryReleaseComObject(sheetsCollection);
                TryReleaseComObject(workbook);
            }
        }

        private bool IsMonitorAwarenessActive()
        {
            var state = _paneStateService.CurrentState;
            return state.WorkbookMonitorMode != WorkbookMonitorMode.All ||
                   state.PanelPositionMode == PanelPositionMode.PerMonitor ||
                   state.PerMonitorVisibility;
        }

        private IReadOnlyList<WorkbookWindowMonitorSignature> CaptureWorkbookWindowMonitorSignatures()
        {
            var result = new List<WorkbookWindowMonitorSignature>();

            // Window→monitor signatures only matter for monitor-aware features (per-monitor docking
            // / visibility / workbook grouping by monitor). When all are off (the common case) skip
            // the all-workbooks × all-windows COM scan that the 750ms watcher would otherwise run.
            if (!IsMonitorAwarenessActive())
            {
                return result;
            }

            Excel.Workbooks workbooks = null;
            try
            {
                workbooks = _application?.Workbooks;
                if (workbooks == null)
                {
                    return result;
                }

                var workbookCount = workbooks.Count;
                for (var w = 1; w <= workbookCount; w++)
                {
                    Excel.Workbook workbook = null;
                    Excel.Windows windows = null;
                    try
                    {
                        workbook = workbooks[w];
                        if (workbook == null ||
                            workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        var workbookKey = ExcelWorkbookIdentity.ResolveKey(workbook);
                        if (string.IsNullOrWhiteSpace(workbookKey))
                        {
                            continue;
                        }

                        windows = workbook.Windows;
                        var windowCount = windows.Count;
                        for (var index = 1; index <= windowCount; index++)
                        {
                            Excel.Window window = null;
                            try
                            {
                                window = windows[index];
                                var windowHandle = Convert.ToInt32(window.Hwnd);
                                result.Add(new WorkbookWindowMonitorSignature(
                                    workbookKey,
                                    windowHandle,
                                    MonitorHelper.GetMonitorDeviceName(windowHandle)));
                            }
                            finally
                            {
                                TryReleaseComObject(window);
                            }
                        }
                    }
                    finally
                    {
                        TryReleaseComObject(windows);
                        TryReleaseComObject(workbook);
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(CaptureWorkbookWindowMonitorSignatures), exception);
            }
            finally
            {
                TryReleaseComObject(workbooks);
            }

            return result
                .OrderBy(item => ExcelWorkbookIdentity.NormalizeKey(item.WorkbookKey), StringComparer.OrdinalIgnoreCase)
                .ThenBy(item => item.WindowHandle)
                .ToList();
        }

        private string GetActiveSheetNameSafe()
        {
            try
            {
                return (_application?.ActiveSheet as dynamic)?.Name as string;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetActiveSheetNameSafe), exception);
                return null;
            }
        }

        private SheetMetadataSignature CreateSheetMetadataSignature(object sheetObject, int index)
        {
            if (sheetObject == null)
            {
                return null;
            }

            try
            {
                var sheet = sheetObject as dynamic;
                var name = sheet?.Name as string;
                if (string.IsNullOrWhiteSpace(name))
                {
                    return null;
                }

                var isVisible = true;
                try
                {
                    isVisible = Convert.ToInt32(sheet.Visible) ==
                                (int)Excel.XlSheetVisibility.xlSheetVisible;
                }
                catch (Exception)
                {
                    isVisible = true;
                }

                return new SheetMetadataSignature(name, index, isVisible);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(CreateSheetMetadataSignature), exception);
                return null;
            }
        }

        private CatalogInvalidation DetermineCatalogInvalidation(
            ActiveWorkbookMetadataSignature currentMetadata,
            IReadOnlyList<WorkbookWindowMonitorSignature> currentWindowMonitors)
        {
            ActiveWorkbookMetadataSignature previousMetadata;
            IReadOnlyList<WorkbookWindowMonitorSignature> previousWindowMonitors;
            lock (_nativeSheetMetadataSync)
            {
                previousMetadata = _lastObservedActiveWorkbookMetadata ?? ActiveWorkbookMetadataSignature.Empty;
                previousWindowMonitors = _lastObservedWorkbookWindowMonitors ?? Array.Empty<WorkbookWindowMonitorSignature>();
            }

            var workbookIdentityChanged = !ExcelWorkbookIdentity.EqualsKey(
                previousMetadata.WorkbookKey,
                currentMetadata?.WorkbookKey);
            var workbookNameChanged = !string.Equals(
                previousMetadata.WorkbookName,
                currentMetadata?.WorkbookName,
                StringComparison.Ordinal);
            var sheetCatalogChanged = !previousMetadata.HasSameSheetCatalog(currentMetadata);
            var activeSheetChanged = !string.Equals(
                previousMetadata.ActiveSheetName,
                currentMetadata?.ActiveSheetName,
                StringComparison.Ordinal);
            var workbookWindowMonitorsChanged = !WorkbookWindowMonitorSignaturesEqual(
                previousWindowMonitors,
                currentWindowMonitors);

            var invalidation = CatalogInvalidation.None;
            if (workbookIdentityChanged || workbookNameChanged)
            {
                invalidation |= CatalogInvalidation.WorkbookCatalog;
            }

            if (workbookIdentityChanged || sheetCatalogChanged)
            {
                invalidation |= CatalogInvalidation.SheetCatalog;
            }

            if (workbookIdentityChanged || sheetCatalogChanged || activeSheetChanged)
            {
                invalidation |= CatalogInvalidation.ActiveContext;
            }

            if (workbookWindowMonitorsChanged)
            {
                invalidation |= CatalogInvalidation.WorkbookCatalog | CatalogInvalidation.ActiveContext;
            }

            return invalidation;
        }

        private static bool WorkbookWindowMonitorSignaturesEqual(
            IReadOnlyList<WorkbookWindowMonitorSignature> left,
            IReadOnlyList<WorkbookWindowMonitorSignature> right)
        {
            if (ReferenceEquals(left, right))
            {
                return true;
            }

            var leftCount = left?.Count ?? 0;
            var rightCount = right?.Count ?? 0;
            if (leftCount != rightCount)
            {
                return false;
            }

            for (var index = 0; index < leftCount; index++)
            {
                if (!left[index].EqualsSignature(right[index]))
                {
                    return false;
                }
            }

            return true;
        }

        private void CheckSyncGroupMonitorViolations(IReadOnlyList<WorkbookWindowMonitorSignature> currentMonitors)
        {
            var state = _paneStateService.CurrentState;
            if (state.WorkbookMonitorMode == WorkbookMonitorMode.All ||
                state.WorkbookSyncGroups == null ||
                state.WorkbookSyncGroups.Length == 0)
            {
                return;
            }

            var violatingGroups = state.WorkbookSyncGroups
                .Where(group =>
                {
                    var monitor1 = GetWorkbookMonitorDeviceName(currentMonitors, group.Key1);
                    var monitor2 = GetWorkbookMonitorDeviceName(currentMonitors, group.Key2);
                    return !string.IsNullOrWhiteSpace(monitor1) &&
                           !string.IsNullOrWhiteSpace(monitor2) &&
                           !string.Equals(monitor1, monitor2, StringComparison.OrdinalIgnoreCase);
                })
                .ToArray();
            if (violatingGroups.Length == 0)
            {
                return;
            }

            var updatedGroups = state.WorkbookSyncGroups
                .Where(group => !violatingGroups.Contains(group))
                .ToArray();
            _paneStateService.UpdateWorkbookSyncGroups(updatedGroups);
        }

        private static string GetWorkbookMonitorDeviceName(
            IReadOnlyList<WorkbookWindowMonitorSignature> monitors,
            string workbookKey)
        {
            return (monitors ?? Array.Empty<WorkbookWindowMonitorSignature>())
                .FirstOrDefault(monitor =>
                    ExcelWorkbookIdentity.EqualsKey(monitor.WorkbookKey, workbookKey) &&
                    !string.IsNullOrWhiteSpace(monitor.MonitorDeviceName))
                ?.MonitorDeviceName;
        }

        private void UpdateNativeSheetMetadataBaseline(
            ActiveWorkbookMetadataSignature metadata,
            IReadOnlyList<WorkbookWindowMonitorSignature> windowMonitors)
        {
            lock (_nativeSheetMetadataSync)
            {
                _lastObservedActiveWorkbookMetadata = metadata ?? ActiveWorkbookMetadataSignature.Empty;
                _lastObservedWorkbookWindowMonitors = windowMonitors ?? Array.Empty<WorkbookWindowMonitorSignature>();
            }
        }

        private void RefreshNativeSheetMetadataBaseline(CatalogRefreshResult refreshResult)
        {
            if (!_paneStateService.CurrentState.IsPaneVisible)
            {
                return;
            }

            var currentMetadata = CaptureActiveWorkbookMetadata();
            var currentWindowMonitors = CaptureWorkbookWindowMonitorSignatures();
            if (refreshResult?.RebuiltSheetCatalog == true)
            {
                UpdateNativeSheetMetadataBaseline(currentMetadata, currentWindowMonitors);
                return;
            }

            MergeNativeSheetMetadataBaseline(currentMetadata, currentWindowMonitors);
        }

        private void MergeNativeSheetMetadataBaseline(
            ActiveWorkbookMetadataSignature currentMetadata,
            IReadOnlyList<WorkbookWindowMonitorSignature> currentWindowMonitors)
        {
            lock (_nativeSheetMetadataSync)
            {
                var previousMetadata = _lastObservedActiveWorkbookMetadata ?? ActiveWorkbookMetadataSignature.Empty;
                var nextMetadata = currentMetadata ?? ActiveWorkbookMetadataSignature.Empty;

                _lastObservedActiveWorkbookMetadata = new ActiveWorkbookMetadataSignature(
                    nextMetadata.WorkbookName,
                    nextMetadata.WorkbookKey,
                    nextMetadata.ActiveSheetName,
                    previousMetadata.Sheets);
                _lastObservedWorkbookWindowMonitors =
                    currentWindowMonitors ?? Array.Empty<WorkbookWindowMonitorSignature>();
            }
        }

        private void InvalidateCatalog(CatalogInvalidation invalidation)
        {
            lock (_invalidationSync)
            {
                if (_disposed)
                {
                    return;
                }

                _pendingInvalidation |= invalidation;
                if (_invalidationQueued)
                {
                    return;
                }

                _invalidationQueued = true;
            }

            ExcelAsyncUtil.QueueAsMacro(ProcessPendingInvalidation);
        }

        private void ProcessPendingInvalidation()
        {
            CatalogInvalidation invalidation;
            lock (_invalidationSync)
            {
                _invalidationQueued = false;
                if (_disposed)
                {
                    return;
                }

                invalidation = _pendingInvalidation;
                _pendingInvalidation = CatalogInvalidation.None;
            }

            if (invalidation == CatalogInvalidation.None)
            {
                return;
            }

            _invalidationBurstCount++;
            ExcelInteropTrace.TraceDebug(
                $"Catalog invalidation burst #{_invalidationBurstCount}: {invalidation}");

            var refreshResult = _catalogService.Refresh(invalidation);

            if (refreshResult.WorkbookCatalogChanged)
            {
                RaiseEventSafely(WorkbookCatalogChanged, nameof(WorkbookCatalogChanged));
            }

            if (refreshResult.SheetCatalogChanged)
            {
                RaiseEventSafely(SheetCatalogChanged, nameof(SheetCatalogChanged));
            }

            if (refreshResult.ActiveWindowChanged)
            {
                RaiseEventSafely(ActiveWindowChanged, nameof(ActiveWindowChanged));
            }

            RefreshNativeSheetMetadataBaseline(refreshResult);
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
                    ExcelInteropTrace.TraceComError(eventName, exception);
                }
            }
        }

        private void OnWorkbookOpen(Excel.Workbook workbook) =>
            InvalidateCatalog(CatalogInvalidation.WorkbookCatalog);

        private void OnNewWorkbook(Excel.Workbook workbook) =>
            InvalidateCatalog(CatalogInvalidation.WorkbookCatalog);

        private void OnWorkbookBeforeClose(Excel.Workbook workbook, ref bool cancel)
        {
            InvalidateCatalog(CatalogInvalidation.WorkbookCatalog);

            var closingKey = ExcelWorkbookIdentity.ResolveKey(workbook);
            if (string.IsNullOrWhiteSpace(closingKey))
            {
                return;
            }

            var state = _paneStateService.CurrentState;
            var matchingGroup = state.WorkbookSyncGroups?.FirstOrDefault(group => group.Contains(closingKey));
            if (matchingGroup == null)
            {
                return;
            }

            if (state.WorkbookSyncClosePolicy == WorkbookSyncClosePolicy.CascadeClose)
            {
                var partnerKey = matchingGroup.GetPartnerKey(closingKey);
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    var partner = FindWorkbookByKey(partnerKey);
                    partner?.Close();
                });
            }

            var updatedGroups = (state.WorkbookSyncGroups ?? Array.Empty<WorkbookSyncGroup>())
                .Where(group => !group.Contains(closingKey))
                .ToArray();
            _paneStateService.UpdateWorkbookSyncGroups(updatedGroups);
        }

        private void OnWorkbookActivate(Excel.Workbook workbook) =>
            InvalidateCatalog(CatalogInvalidation.ActiveContext);

        private void OnWorkbookAfterSave(Excel.Workbook workbook, bool success)
        {
            InvalidateCatalog(CatalogInvalidation.WorkbookCatalog);
        }

        private void OnSheetBeforeDelete(object sheet) =>
            InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);

        private void OnSheetActivate(object sheet) =>
            InvalidateCatalog(CatalogInvalidation.ActiveContext);

        private void OnSheetDeactivate(object sheet) =>
            InvalidateCatalog(CatalogInvalidation.ActiveContext);

        private void OnWorkbookNewSheet(Excel.Workbook workbook, object sheet) =>
            InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);

        private void OnWindowActivate(Excel.Workbook workbook, Excel.Window window)
        {
            InvalidateCatalog(CatalogInvalidation.WorkbookCatalog | CatalogInvalidation.ActiveContext);

            if (Volatile.Read(ref _workbookSyncApplyDepth) > 0)
            {
                return;
            }

            var activatedKey = ExcelWorkbookIdentity.ResolveKey(workbook);
            if (string.IsNullOrWhiteSpace(activatedKey))
            {
                return;
            }

            var matchingGroup = _paneStateService.CurrentState.WorkbookSyncGroups?
                .FirstOrDefault(group => group.Contains(activatedKey));
            if (matchingGroup == null)
            {
                return;
            }

            var partnerKey = matchingGroup.GetPartnerKey(activatedKey);
            if (string.IsNullOrWhiteSpace(partnerKey) ||
                ExcelWorkbookIdentity.EqualsKey(activatedKey, partnerKey) ||
                !TryCaptureWorkbookPosition(partnerKey, out var position))
            {
                return;
            }

            var activatedWindowHandle = ReadWindowHandle(window);
            var requestVersion = Interlocked.Increment(ref _workbookSyncActivationVersion);
            ExcelAsyncUtil.QueueAsMacro(
                () => TryApplyWorkbookPositionForActivation(
                    activatedKey,
                    activatedWindowHandle,
                    position,
                    requestVersion));
        }

        private void OnWindowResize(Excel.Workbook workbook, Excel.Window window) =>
            InvalidateCatalog(CatalogInvalidation.ActiveContext);

        private void OnSheetChange(object sheet, Excel.Range target)
        {
            if (_disposed)
            {
                return;
            }

            RaiseEventSafely(ActiveSheetDataChanged, nameof(ActiveSheetDataChanged));
        }

        private static string GetWorkbookFullPathOrNull(Excel.Workbook workbook)
        {
            if (workbook == null || string.IsNullOrWhiteSpace(workbook.Path))
            {
                return null;
            }

            return workbook.FullName;
        }

        private void ProcessShapeRecursive(
            Excel.Shape shape,
            double visibleRight,
            ShapeTextFitSummary summary,
            string sheetName,
            string parentPath,
            string[] parentPathSegments,
            IList<ShapeTextFitUndoSnapshot> undoSnapshots)
        {
            if (shape == null)
            {
                return;
            }

            var shapeName = GetShapeNameSafe(shape);
            var shapePathSegments = AppendShapePath(parentPathSegments, shapeName);
            var shapePath = BuildShapePath(sheetName, shapePathSegments);
            if (IsGroupShape(shape))
            {
                ProcessGroupedShape(
                    shape,
                    visibleRight,
                    summary,
                    sheetName,
                    shapePath,
                    shapePathSegments,
                    undoSnapshots);
                return;
            }

            ProcessLeafShape(shape, visibleRight, summary, shapePath, shapePathSegments, undoSnapshots);
        }

        private void ProcessGroupedShape(
            Excel.Shape shape,
            double visibleRight,
            ShapeTextFitSummary summary,
            string sheetName,
            string shapePath,
            string[] shapePathSegments,
            IList<ShapeTextFitUndoSnapshot> undoSnapshots)
        {
            object groupItems = null;
            try
            {
                groupItems = ((dynamic)shape).GroupItems();
                var childCount = Convert.ToInt32(((dynamic)groupItems).Count);
                for (var index = 1; index <= childCount; index++)
                {
                    Excel.Shape childShape = null;
                    try
                    {
                        childShape = (Excel.Shape)((dynamic)groupItems).Item(index);
                        ProcessShapeRecursive(
                            childShape,
                            visibleRight,
                            summary,
                            sheetName,
                            shapePath,
                            shapePathSegments,
                            undoSnapshots);
                    }
                    finally
                    {
                        TryReleaseComObject(childShape);
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ProcessGroupedShape), exception);
                summary.Failed++;
                summary.AddMessage($"Unable to inspect grouped shape '{shapePath}': {exception.Message}");
            }
            finally
            {
                TryReleaseComObject(groupItems);
            }
        }

        private void ProcessLeafShape(
            Excel.Shape shape,
            double visibleRight,
            ShapeTextFitSummary summary,
            string shapePath,
            string[] shapePathSegments,
            IList<ShapeTextFitUndoSnapshot> undoSnapshots)
        {
            summary.Scanned++;

            object textFrame = null;
            try
            {
                textFrame = ((dynamic)shape).TextFrame2;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ProcessLeafShape), exception);
                summary.Skipped++;
                return;
            }

            try
            {
                if (Convert.ToInt32(((dynamic)textFrame).HasText) != MsoTriStateTrue)
                {
                    summary.Skipped++;
                    return;
                }

                var initialMetrics = CaptureShapeTextMetrics(shape, textFrame);
                if (!IsTextOverflowing(initialMetrics))
                {
                    return;
                }

                var originalWordWrap = Convert.ToInt32(((dynamic)textFrame).WordWrap);
                var originalAutoSize = Convert.ToInt32(((dynamic)textFrame).AutoSize);
                var widthAdjusted = false;
                var heightAdjusted = false;
                ((dynamic)textFrame).AutoSize = MsoAutoSizeNone;

                try
                {
                    ((dynamic)textFrame).WordWrap = MsoTriStateFalse;
                    var noWrapMetrics = CaptureShapeTextMetrics(shape, textFrame);
                    var requiredWidth = noWrapMetrics.BoundWidth +
                                        noWrapMetrics.MarginLeft +
                                        noWrapMetrics.MarginRight +
                                        ShapeTextFitPaddingPoints;
                    var maxWidth = Math.Max(noWrapMetrics.ShapeWidth, visibleRight - noWrapMetrics.ShapeLeft);
                    var targetWidth = double.IsInfinity(visibleRight)
                        ? requiredWidth
                        : Math.Min(requiredWidth, maxWidth);
                    if (targetWidth > noWrapMetrics.ShapeWidth + ShapeTextResizeTolerancePoints)
                    {
                        shape.Width = (float)targetWidth;
                        widthAdjusted = true;
                    }
                }
                finally
                {
                    ((dynamic)textFrame).WordWrap = originalWordWrap;
                }

                var afterWidthMetrics = CaptureShapeTextMetrics(shape, textFrame);
                if (afterWidthMetrics.BoundHeight >
                    afterWidthMetrics.InnerHeight + ShapeTextOverflowTolerancePoints)
                {
                    var requiredHeight = afterWidthMetrics.BoundHeight +
                                         afterWidthMetrics.MarginTop +
                                         afterWidthMetrics.MarginBottom +
                                         ShapeTextFitPaddingPoints;
                    if (requiredHeight > afterWidthMetrics.ShapeHeight + ShapeTextResizeTolerancePoints)
                    {
                        shape.Height = (float)requiredHeight;
                        heightAdjusted = true;
                    }
                }

                var finalMetrics = CaptureShapeTextMetrics(shape, textFrame);
                if (widthAdjusted || heightAdjusted || originalAutoSize != MsoAutoSizeNone)
                {
                    undoSnapshots.Add(
                        new ShapeTextFitUndoSnapshot(
                            shapePath,
                            shapePathSegments,
                            (float)initialMetrics.ShapeWidth,
                            (float)initialMetrics.ShapeHeight,
                            originalWordWrap,
                            originalAutoSize));
                }

                if (widthAdjusted)
                {
                    summary.ResizedWidth++;
                }

                if (heightAdjusted)
                {
                    summary.ResizedHeightFallback++;
                }

                if (IsTextOverflowing(finalMetrics))
                {
                    summary.Failed++;
                    summary.AddMessage($"Shape '{shapePath}' still has hidden text after resizing.");
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ProcessLeafShape), exception);
                summary.Failed++;
                summary.AddMessage($"Unable to resize shape '{shapePath}': {exception.Message}");
            }
            finally
            {
                TryRestoreTextFrameState(textFrame);
                TryReleaseComObject(textFrame);
            }
        }

        private bool TryGetVisibleRightBoundary(out double visibleRight)
        {
            visibleRight = double.PositiveInfinity;
            Excel.Range visibleRange = null;
            try
            {
                var activeWindow = _application?.ActiveWindow;
                if (activeWindow == null)
                {
                    return false;
                }

                visibleRange = activeWindow.VisibleRange;
                if (visibleRange == null)
                {
                    return false;
                }

                visibleRight = visibleRange.Left + visibleRange.Width;
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryGetVisibleRightBoundary), exception);
                visibleRight = double.PositiveInfinity;
                return false;
            }
            finally
            {
                TryReleaseComObject(visibleRange);
            }
        }

        private void RegisterShapeTextFitUndo(
            string workbookKey,
            string sheetName,
            IReadOnlyList<ShapeTextFitUndoSnapshot> undoSnapshots,
            ShapeTextFitSummary summary)
        {
            ClearShapeTextFitUndoState();

            if (undoSnapshots == null || undoSnapshots.Count == 0)
            {
                return;
            }

            if (string.IsNullOrWhiteSpace(workbookKey) || string.IsNullOrWhiteSpace(sheetName))
            {
                summary.AddMessage("Undo is unavailable because the active workbook could not be identified.");
                return;
            }

            try
            {
                StoreShapeTextFitUndoState(new ShapeTextFitUndoState(workbookKey, sheetName, undoSnapshots));
                _application?.OnUndo("Undo Fit Shape Text", ShapeTextFitUndoCommand.CommandName);
            }
            catch (Exception exception)
            {
                ClearShapeTextFitUndoState();
                ExcelInteropTrace.TraceComError(nameof(RegisterShapeTextFitUndo), exception);
                summary.AddMessage($"Undo is unavailable for this resize: {exception.Message}");
            }
        }

        private void StoreShapeTextFitUndoState(ShapeTextFitUndoState undoState)
        {
            lock (_shapeTextFitUndoSync)
            {
                _lastShapeTextFitUndoState = undoState;
            }
        }

        private ShapeTextFitUndoState ConsumeShapeTextFitUndoState()
        {
            lock (_shapeTextFitUndoSync)
            {
                var undoState = _lastShapeTextFitUndoState;
                _lastShapeTextFitUndoState = null;
                return undoState;
            }
        }

        private void ClearShapeTextFitUndoState()
        {
            lock (_shapeTextFitUndoSync)
            {
                _lastShapeTextFitUndoState = null;
            }
        }

        private bool TryRestoreShapeTextFitSnapshot(Excel.Worksheet worksheet, ShapeTextFitUndoSnapshot snapshot)
        {
            Excel.Shape shape = null;
            object textFrame = null;
            try
            {
                shape = TryResolveShapeByPath(worksheet, snapshot.ShapePathSegments);
                if (shape == null)
                {
                    return false;
                }

                textFrame = ((dynamic)shape).TextFrame2;
                shape.Width = snapshot.Width;
                shape.Height = snapshot.Height;
                ((dynamic)textFrame).WordWrap = snapshot.WordWrap;
                ((dynamic)textFrame).AutoSize = snapshot.AutoSize;
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryRestoreShapeTextFitSnapshot), exception);
                return false;
            }
            finally
            {
                TryReleaseComObject(textFrame);
                TryReleaseComObject(shape);
            }
        }

        private static Excel.Shape TryResolveShapeByPath(Excel.Worksheet worksheet, IReadOnlyList<string> shapePathSegments)
        {
            if (worksheet == null || shapePathSegments == null || shapePathSegments.Count == 0)
            {
                return null;
            }

            object collection = null;
            try
            {
                collection = worksheet.Shapes;
                for (var index = 0; index < shapePathSegments.Count; index++)
                {
                    Excel.Shape shape = null;
                    object nextCollection = null;
                    try
                    {
                        shape = TryGetShapeFromCollectionByName(collection, shapePathSegments[index]);
                        if (shape == null)
                        {
                            return null;
                        }

                        if (index == shapePathSegments.Count - 1)
                        {
                            var resolvedShape = shape;
                            shape = null;
                            return resolvedShape;
                        }

                        nextCollection = ((dynamic)shape).GroupItems();
                    }
                    catch (Exception exception)
                    {
                        ExcelInteropTrace.TraceComError(nameof(TryResolveShapeByPath), exception);
                        TryReleaseComObject(shape);
                        return null;
                    }
                    finally
                    {
                        TryReleaseComObject(collection);
                        collection = nextCollection;
                        TryReleaseComObject(shape);
                    }
                }
            }
            finally
            {
                TryReleaseComObject(collection);
            }

            return null;
        }

        private static Excel.Shape TryGetShapeFromCollectionByName(object shapeCollection, string shapeName)
        {
            if (shapeCollection == null || string.IsNullOrWhiteSpace(shapeName))
            {
                return null;
            }

            try
            {
                var shapeByName = (Excel.Shape)((dynamic)shapeCollection).Item(shapeName);
                if (shapeByName != null)
                {
                    return shapeByName;
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryGetShapeFromCollectionByName), exception);
            }

            try
            {
                var count = Convert.ToInt32(((dynamic)shapeCollection).Count);
                for (var index = 1; index <= count; index++)
                {
                    Excel.Shape shape = null;
                    try
                    {
                        shape = (Excel.Shape)((dynamic)shapeCollection).Item(index);
                        if (string.Equals(shape?.Name, shapeName, StringComparison.Ordinal))
                        {
                            var resolvedShape = shape;
                            shape = null;
                            return resolvedShape;
                        }
                    }
                    finally
                    {
                        TryReleaseComObject(shape);
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryGetShapeFromCollectionByName), exception);
            }

            return null;
        }

        private static void TryRestoreTextFrameState(object textFrame)
        {
            if (textFrame == null)
            {
                return;
            }

            try
            {
                if (Convert.ToInt32(((dynamic)textFrame).AutoSize) != MsoAutoSizeNone)
                {
                    ((dynamic)textFrame).AutoSize = MsoAutoSizeNone;
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryRestoreTextFrameState), exception);
            }
        }

        private static bool IsGroupShape(Excel.Shape shape)
        {
            try
            {
                return Convert.ToInt32(((dynamic)shape).Type) == MsoShapeTypeGroup;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(IsGroupShape), exception);
                return false;
            }
        }

        private static bool IsImageShape(Excel.Shape shape)
        {
            try
            {
                var type = Convert.ToInt32(((dynamic)shape).Type);
                return type == MsoShapeTypePicture || type == MsoShapeTypeLinkedPicture;
            }
            catch (Exception)
            {
                return false;
            }
        }

        private static ShapeTextMetrics CaptureShapeTextMetrics(Excel.Shape shape, object textFrame)
        {
            object textRange = null;
            try
            {
                textRange = ((dynamic)textFrame).TextRange;
                var marginLeft = Convert.ToDouble(((dynamic)textFrame).MarginLeft);
                var marginRight = Convert.ToDouble(((dynamic)textFrame).MarginRight);
                var marginTop = Convert.ToDouble(((dynamic)textFrame).MarginTop);
                var marginBottom = Convert.ToDouble(((dynamic)textFrame).MarginBottom);
                var shapeWidth = Convert.ToDouble(shape.Width);
                var shapeHeight = Convert.ToDouble(shape.Height);
                return new ShapeTextMetrics(
                    shapeLeft: Convert.ToDouble(shape.Left),
                    shapeWidth: shapeWidth,
                    shapeHeight: shapeHeight,
                    marginLeft: marginLeft,
                    marginRight: marginRight,
                    marginTop: marginTop,
                    marginBottom: marginBottom,
                    boundWidth: Convert.ToDouble(((dynamic)textRange).BoundWidth),
                    boundHeight: Convert.ToDouble(((dynamic)textRange).BoundHeight));
            }
            finally
            {
                TryReleaseComObject(textRange);
            }
        }

        private static bool IsTextOverflowing(ShapeTextMetrics metrics)
        {
            return metrics.BoundWidth > metrics.InnerWidth + ShapeTextOverflowTolerancePoints ||
                   metrics.BoundHeight > metrics.InnerHeight + ShapeTextOverflowTolerancePoints;
        }

        private static string[] AppendShapePath(IReadOnlyList<string> parentPathSegments, string shapeName)
        {
            var parentCount = parentPathSegments?.Count ?? 0;
            var pathSegments = new string[parentCount + 1];
            for (var index = 0; index < parentCount; index++)
            {
                pathSegments[index] = parentPathSegments[index];
            }

            pathSegments[parentCount] = string.IsNullOrWhiteSpace(shapeName)
                ? "UnknownShape"
                : shapeName;
            return pathSegments;
        }

        private static string BuildShapePath(string sheetName, IReadOnlyList<string> shapePathSegments)
        {
            if (shapePathSegments == null || shapePathSegments.Count == 0)
            {
                return sheetName;
            }

            return $"{sheetName} > {string.Join(" > ", shapePathSegments)}";
        }

        private static string GetShapeNameSafe(Excel.Shape shape)
        {
            try
            {
                return shape?.Name;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetShapeNameSafe), exception);
                return "UnknownShape";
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

        private readonly struct ShapeTextMetrics
        {
            public ShapeTextMetrics(
                double shapeLeft,
                double shapeWidth,
                double shapeHeight,
                double marginLeft,
                double marginRight,
                double marginTop,
                double marginBottom,
                double boundWidth,
                double boundHeight)
            {
                ShapeLeft = shapeLeft;
                ShapeWidth = shapeWidth;
                ShapeHeight = shapeHeight;
                MarginLeft = marginLeft;
                MarginRight = marginRight;
                MarginTop = marginTop;
                MarginBottom = marginBottom;
                BoundWidth = boundWidth;
                BoundHeight = boundHeight;
            }

            public double ShapeLeft { get; }

            public double ShapeWidth { get; }

            public double ShapeHeight { get; }

            public double MarginLeft { get; }

            public double MarginRight { get; }

            public double MarginTop { get; }

            public double MarginBottom { get; }

            public double BoundWidth { get; }

            public double BoundHeight { get; }

            public double InnerWidth => Math.Max(0d, ShapeWidth - MarginLeft - MarginRight);

            public double InnerHeight => Math.Max(0d, ShapeHeight - MarginTop - MarginBottom);
        }

        private sealed class ShapeTextFitUndoState
        {
            public ShapeTextFitUndoState(
                string workbookKey,
                string sheetName,
                IReadOnlyList<ShapeTextFitUndoSnapshot> snapshots)
            {
                WorkbookKey = workbookKey;
                SheetName = sheetName;
                Snapshots = snapshots ?? Array.Empty<ShapeTextFitUndoSnapshot>();
            }

            public string WorkbookKey { get; }

            public string SheetName { get; }

            public IReadOnlyList<ShapeTextFitUndoSnapshot> Snapshots { get; }
        }

        private sealed class ShapeTextFitUndoSnapshot
        {
            public ShapeTextFitUndoSnapshot(
                string displayPath,
                IReadOnlyList<string> shapePathSegments,
                float width,
                float height,
                int wordWrap,
                int autoSize)
            {
                DisplayPath = displayPath;
                ShapePathSegments = shapePathSegments?.ToArray() ?? Array.Empty<string>();
                Width = width;
                Height = height;
                WordWrap = wordWrap;
                AutoSize = autoSize;
            }

            public string DisplayPath { get; }

            public IReadOnlyList<string> ShapePathSegments { get; }

            public float Width { get; }

            public float Height { get; }

            public int WordWrap { get; }

            public int AutoSize { get; }
        }

        private sealed class VersionHighlightUndoState
        {
            public VersionHighlightUndoState(
                string workbookKey,
                string sheetName,
                IReadOnlyList<VersionHighlightUndoSnapshot> snapshots)
            {
                WorkbookKey = workbookKey;
                SheetName = sheetName;
                Snapshots = snapshots ?? Array.Empty<VersionHighlightUndoSnapshot>();
            }

            public string WorkbookKey { get; }

            public string SheetName { get; }

            public IReadOnlyList<VersionHighlightUndoSnapshot> Snapshots { get; }
        }

        private sealed class VersionHighlightUndoSnapshot
        {
            public VersionHighlightUndoSnapshot(
                int row,
                int firstColumn,
                IReadOnlyList<VersionHighlightCellFill> cells)
            {
                Row = row;
                FirstColumn = firstColumn;
                Cells = cells ?? Array.Empty<VersionHighlightCellFill>();
            }

            public int Row { get; }

            public int FirstColumn { get; }

            public IReadOnlyList<VersionHighlightCellFill> Cells { get; }
        }

        private readonly struct VersionHighlightCellFill
        {
            public VersionHighlightCellFill(bool hadFill, int oleColor)
            {
                HadFill = hadFill;
                OleColor = oleColor;
            }

            public bool HadFill { get; }

            public int OleColor { get; }
        }

        private struct WorkbookSyncPosition
        {
            public int SheetIndex;
            public int ScrollRow;
            public int ScrollColumn;
            public int ActiveRow;
            public int ActiveColumn;
        }

        private sealed class WorkbookWindowMonitorSignature
        {
            public WorkbookWindowMonitorSignature(
                string workbookKey,
                int windowHandle,
                string monitorDeviceName)
            {
                WorkbookKey = workbookKey;
                WindowHandle = windowHandle;
                MonitorDeviceName = monitorDeviceName;
            }

            public string WorkbookKey { get; }

            public int WindowHandle { get; }

            public string MonitorDeviceName { get; }

            public bool EqualsSignature(WorkbookWindowMonitorSignature other)
            {
                return other != null &&
                       ExcelWorkbookIdentity.EqualsKey(WorkbookKey, other.WorkbookKey) &&
                       WindowHandle == other.WindowHandle &&
                       string.Equals(MonitorDeviceName, other.MonitorDeviceName, StringComparison.OrdinalIgnoreCase);
            }
        }

        private sealed class ActiveWorkbookMetadataSignature
        {
            public static readonly ActiveWorkbookMetadataSignature Empty =
                new ActiveWorkbookMetadataSignature(null, null, null, Array.Empty<SheetMetadataSignature>());

            public ActiveWorkbookMetadataSignature(
                string workbookName,
                string workbookKey,
                string activeSheetName,
                IReadOnlyList<SheetMetadataSignature> sheets)
            {
                WorkbookName = workbookName;
                WorkbookKey = workbookKey;
                ActiveSheetName = activeSheetName;
                Sheets = sheets ?? Array.Empty<SheetMetadataSignature>();
            }

            public string WorkbookName { get; }

            public string WorkbookKey { get; }

            public string ActiveSheetName { get; }

            public IReadOnlyList<SheetMetadataSignature> Sheets { get; }

            public bool HasSameSheetCatalog(ActiveWorkbookMetadataSignature other)
            {
                if (other == null || Sheets.Count != other.Sheets.Count)
                {
                    return false;
                }

                for (var index = 0; index < Sheets.Count; index++)
                {
                    if (!Sheets[index].EqualsSignature(other.Sheets[index]))
                    {
                        return false;
                    }
                }

                return true;
            }
        }

        private sealed class SheetMetadataSignature
        {
            public SheetMetadataSignature(string name, int index, bool isVisible)
            {
                Name = name;
                Index = index;
                IsVisible = isVisible;
            }

            public string Name { get; }

            public int Index { get; }

            public bool IsVisible { get; }

            public bool EqualsSignature(SheetMetadataSignature other)
            {
                return other != null &&
                       string.Equals(Name, other.Name, StringComparison.Ordinal) &&
                       Index == other.Index &&
                       IsVisible == other.IsVisible;
            }
        }
    }
}

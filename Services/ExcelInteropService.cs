using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using XlPilot.Models;

namespace XlPilot.Services
{
    internal sealed class ExcelInteropService : IDisposable
    {
        private readonly Excel.Application _application;
        private readonly Excel.AppEvents_Event _applicationEvents;
        private readonly ExcelCatalogSnapshotService _catalogService;
        private readonly ExcelSearchService _searchService;
        private readonly object _invalidationSync = new object();

        private CatalogInvalidation _pendingInvalidation;
        private bool _invalidationQueued;
        private bool _disposed;
        private int _invalidationBurstCount;

        public ExcelInteropService()
        {
            _application = (Excel.Application)ExcelDnaUtil.Application;
            _applicationEvents = (Excel.AppEvents_Event)_application;
            _catalogService = new ExcelCatalogSnapshotService(_application);
            _searchService = new ExcelSearchService(_application);
            AttachEvents();
        }

        public event EventHandler WorkbookCatalogChanged;

        public event EventHandler SheetCatalogChanged;

        public event EventHandler ActiveWindowChanged;

        public int? GetActiveWindowHandle() => _catalogService.GetActiveWindowHandle();

        public string GetActiveWorkbookName() => _catalogService.GetActiveWorkbookName();

        public string GetActiveSheetName() => _catalogService.GetActiveSheetName();

        public IReadOnlyList<WorkbookItem> GetAllWorkbooks() => _catalogService.GetAllWorkbooks();

        public IReadOnlyList<SheetItem> GetAllSheets(bool includeHiddenSheets) =>
            _catalogService.GetAllSheets(includeHiddenSheets);

        public void ActivateWorkbook(string workbookKey)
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

                    ActivateWorkbookIfNeeded(workbook, workbookKey);
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ActivateWorkbook), exception);
                }
            });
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

        private void ActivateWorkbookIfNeeded(Excel.Workbook workbook, string workbookKey)
        {
            if (workbook == null || string.IsNullOrWhiteSpace(workbookKey))
            {
                return;
            }

            var activeWorkbookKey = ExcelWorkbookIdentity.ResolveKey(_application?.ActiveWorkbook);
            if (!ExcelWorkbookIdentity.EqualsKey(activeWorkbookKey, workbookKey))
            {
                ExcelInteropTrace.TraceDebug(
                    $"Activating workbook from panel. active='{activeWorkbookKey ?? "<none>"}', target='{workbookKey}'.");
                workbook.Activate();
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

        private void OnWorkbookBeforeClose(Excel.Workbook workbook, ref bool cancel) =>
            InvalidateCatalog(CatalogInvalidation.WorkbookCatalog);

        private void OnWorkbookActivate(Excel.Workbook workbook) =>
            InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);

        private void OnWorkbookAfterSave(Excel.Workbook workbook, bool success) =>
            InvalidateCatalog(CatalogInvalidation.WorkbookCatalog);

        private void OnSheetActivate(object sheet) =>
            InvalidateCatalog(CatalogInvalidation.ActiveContext);

        private void OnSheetDeactivate(object sheet) =>
            InvalidateCatalog(CatalogInvalidation.ActiveContext);

        private void OnWorkbookNewSheet(Excel.Workbook workbook, object sheet) =>
            InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);

        private void OnWindowActivate(Excel.Workbook workbook, Excel.Window window) =>
            InvalidateCatalog(CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);
    }
}

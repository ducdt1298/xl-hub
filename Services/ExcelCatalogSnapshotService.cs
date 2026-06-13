using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using XlHub.Models;

namespace XlHub.Services
{
    [Flags]
    internal enum CatalogInvalidation
    {
        None = 0,
        WorkbookCatalog = 1,
        SheetCatalog = 2,
        ActiveContext = 4
    }

    internal sealed class CatalogRefreshResult
    {
        public CatalogInvalidation AppliedInvalidation { get; set; }

        public bool WorkbookCatalogChanged { get; set; }

        public bool SheetCatalogChanged { get; set; }

        public bool ActiveWindowChanged { get; set; }

        public bool RebuiltWorkbookCatalog { get; set; }

        public bool RebuiltSheetCatalog { get; set; }
    }

    internal sealed class ExcelCatalogSnapshotService
    {
        private const string PersonalWorkbookName = "PERSONAL.XLSB";

        private readonly Excel.Application _application;
        private ExcelCatalogSnapshot _snapshot = ExcelCatalogSnapshot.Empty;
        private int _refreshCount;

        public ExcelCatalogSnapshotService(Excel.Application application)
        {
            _application = application ?? throw new ArgumentNullException(nameof(application));
            Refresh(CatalogInvalidation.WorkbookCatalog | CatalogInvalidation.SheetCatalog | CatalogInvalidation.ActiveContext);
        }

        public int? GetActiveWindowHandle() => _snapshot.ActiveWindowHandle;

        public string GetActiveWorkbookName() => _snapshot.ActiveWorkbookName;

        public string GetActiveWorkbookKey() => _snapshot.ActiveWorkbookKey;

        public string GetActiveSheetName() => _snapshot.ActiveSheetName;

        public IReadOnlyList<WorkbookItem> GetAllWorkbooks()
        {
            return _snapshot.Workbooks
                .Select(item => new WorkbookItem
                {
                    Name = item.Name,
                    FullPath = item.FullPath,
                    Key = item.Key,
                    WindowHandle = item.WindowHandle,
                    WindowHandles = item.WindowHandles,
                    IsActive = item.IsActive
                })
                .ToList();
        }

        public IReadOnlyList<SheetItem> GetAllSheets(bool includeHiddenSheets)
        {
            return GetSheetsForWorkbook(_snapshot.ActiveWorkbookKey, includeHiddenSheets);
        }

        public IReadOnlyList<SheetItem> GetSheetsForWorkbook(string workbookKey, bool includeHiddenSheets)
        {
            return _snapshot.Sheets
                .Where(item =>
                    ExcelWorkbookIdentity.EqualsKey(item.WorkbookKey, workbookKey) &&
                    (includeHiddenSheets || item.IsVisible))
                .Select(item => new SheetItem
                {
                    Name = item.Name,
                    EditName = item.Name,
                    WorkbookKey = item.WorkbookKey,
                    Index = item.Index,
                    IsVisible = item.IsVisible,
                    IsActive = item.IsActive
                })
                .ToList();
        }

        public CatalogRefreshResult Refresh(CatalogInvalidation invalidation)
        {
            if (invalidation == CatalogInvalidation.None)
            {
                return new CatalogRefreshResult
                {
                    AppliedInvalidation = CatalogInvalidation.None
                };
            }

            var previous = _snapshot;
            var activeContext = ReadActiveContext();

            var shouldRebuildWorkbooks =
                (invalidation & CatalogInvalidation.WorkbookCatalog) != 0 ||
                previous.IsEmpty;

            var activeWorkbookChanged = !ExcelWorkbookIdentity.EqualsKey(
                previous.ActiveWorkbookKey,
                activeContext.ActiveWorkbookKey);
            var shouldRebuildSheets =
                (invalidation & CatalogInvalidation.SheetCatalog) != 0 ||
                previous.IsEmpty ||
                activeWorkbookChanged ||
                shouldRebuildWorkbooks;

            var workbooks = shouldRebuildWorkbooks
                ? ReadWorkbooks(activeContext.ActiveWorkbookKey, activeContext.ActiveWindowHandle)
                : UpdateWorkbookActivity(
                    previous.Workbooks,
                    activeContext.ActiveWorkbookKey,
                    activeContext.ActiveWindowHandle);

            var sheets = shouldRebuildSheets
                ? ReadSheets(activeContext.ActiveWorkbookKey, activeContext.ActiveSheetName)
                : UpdateSheetActivity(
                    previous.Sheets,
                    activeContext.ActiveWorkbookKey,
                    activeContext.ActiveSheetName);

            if (invalidation == CatalogInvalidation.ActiveContext &&
                ReferenceEquals(workbooks, previous.Workbooks) &&
                ReferenceEquals(sheets, previous.Sheets))
            {
                ExcelInteropTrace.TraceDebug(
                    "Snapshot refresh reused workbook and sheet lists for active context only.");
            }

            var next = new ExcelCatalogSnapshot(activeContext, workbooks, sheets);
            _snapshot = next;

            _refreshCount++;
            ExcelInteropTrace.TraceDebug(
                $"Snapshot refresh #{_refreshCount}: invalidation={invalidation}, " +
                $"rebuildWorkbooks={shouldRebuildWorkbooks}, rebuildSheets={shouldRebuildSheets}, " +
                $"activeWorkbook='{activeContext.ActiveWorkbookName ?? "<none>"}', " +
                $"activeSheet='{activeContext.ActiveSheetName ?? "<none>"}'.");

            return new CatalogRefreshResult
            {
                AppliedInvalidation = invalidation,
                WorkbookCatalogChanged = !WorkbookListsEqual(previous.Workbooks, next.Workbooks),
                SheetCatalogChanged =
                    !ExcelWorkbookIdentity.EqualsKey(previous.ActiveWorkbookKey, next.ActiveWorkbookKey) ||
                    !SheetListsEqual(previous.Sheets, next.Sheets),
                ActiveWindowChanged = previous.ActiveWindowHandle != next.ActiveWindowHandle,
                RebuiltWorkbookCatalog = shouldRebuildWorkbooks,
                RebuiltSheetCatalog = shouldRebuildSheets
            };
        }

        private ActiveContextSnapshot ReadActiveContext()
        {
            Excel.Window activeWindow = null;
            Excel.Workbook workbook = null;
            object activeSheet = null;
            try
            {
                activeWindow = _application?.ActiveWindow;
                int? activeWindowHandle = activeWindow != null ? Convert.ToInt32(activeWindow.Hwnd) : (int?)null;

                workbook = _application?.ActiveWorkbook;
                if (workbook == null ||
                    workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                {
                    return new ActiveContextSnapshot(activeWindowHandle, null, null, null);
                }

                var activeWorkbookName = workbook.Name;
                var fullPath = ExcelWorkbookIdentity.ResolveFullPath(workbook);

                string activeSheetName = null;
                try
                {
                    activeSheet = _application.ActiveSheet;
                    activeSheetName = (activeSheet as dynamic)?.Name as string;
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(ReadActiveContext), exception);
                }

                return new ActiveContextSnapshot(
                    activeWindowHandle,
                    activeWorkbookName,
                    ExcelWorkbookIdentity.BuildKey(activeWorkbookName, fullPath),
                    activeSheetName);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadActiveContext), exception);
                return new ActiveContextSnapshot(null, null, null, null);
            }
            finally
            {
                TryReleaseComObject(activeSheet);
                TryReleaseComObject(workbook);
                TryReleaseComObject(activeWindow);
            }
        }

        private IReadOnlyList<WorkbookSnapshot> ReadWorkbooks(string activeWorkbookKey, int? activeWindowHandle)
        {
            var result = new List<WorkbookSnapshot>();
            Excel.Workbooks workbooks = null;
            try
            {
                workbooks = _application?.Workbooks;
                if (workbooks == null)
                {
                    return result;
                }

                var count = workbooks.Count;
                for (var i = 1; i <= count; i++)
                {
                    Excel.Workbook workbook = null;
                    try
                    {
                        workbook = workbooks[i];
                        if (workbook == null ||
                            workbook.Name.Equals(PersonalWorkbookName, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        var fullPath = ExcelWorkbookIdentity.ResolveFullPath(workbook);
                        var key = ExcelWorkbookIdentity.BuildKey(workbook.Name, fullPath);
                        var windowHandles = ReadWorkbookWindowHandles(workbook);
                        var windowMonitorDeviceNames = windowHandles
                            .Select(MonitorHelper.GetMonitorDeviceName)
                            .ToArray();
                        var isActive = ExcelWorkbookIdentity.EqualsKey(key, activeWorkbookKey);
                        var primaryWindowHandle = windowHandles.Count > 0
                            ? (isActive && activeWindowHandle.HasValue
                                ? activeWindowHandle
                                : (int?)windowHandles[0])
                            : null;

                        result.Add(new WorkbookSnapshot(
                            workbook.Name,
                            fullPath,
                            key,
                            isActive,
                            primaryWindowHandle,
                            windowHandles,
                            windowMonitorDeviceNames));
                    }
                    finally
                    {
                        TryReleaseComObject(workbook);
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadWorkbooks), exception);
            }
            finally
            {
                TryReleaseComObject(workbooks);
            }

            return result;
        }

        private static IReadOnlyList<int> ReadWorkbookWindowHandles(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                return Array.Empty<int>();
            }

            Excel.Windows windows = null;
            try
            {
                windows = workbook.Windows;
                var count = windows.Count;
                var result = new List<int>(count);
                for (var index = 1; index <= count; index++)
                {
                    Excel.Window window = null;
                    try
                    {
                        window = windows[index];
                        result.Add(Convert.ToInt32(window.Hwnd));
                    }
                    finally
                    {
                        TryReleaseComObject(window);
                    }
                }

                return result;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadWorkbookWindowHandles), exception);
                return Array.Empty<int>();
            }
            finally
            {
                TryReleaseComObject(windows);
            }
        }

        private IReadOnlyList<SheetSnapshot> ReadSheets(string activeWorkbookKey, string activeSheetName)
        {
            var result = new List<SheetSnapshot>();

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
                    Excel.Sheets sheets = null;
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

                        var localActiveSheetName = ExcelWorkbookIdentity.EqualsKey(workbookKey, activeWorkbookKey)
                            ? activeSheetName
                            : ReadWorkbookActiveSheetName(workbook);

                        sheets = workbook.Sheets;
                        var sheetCount = sheets.Count;
                        for (var index = 1; index <= sheetCount; index++)
                        {
                            object sheetObject = null;
                            try
                            {
                                sheetObject = sheets[index];
                                var item = CreateSheetSnapshot(sheetObject, workbookKey, index, localActiveSheetName);
                                if (item != null)
                                {
                                    result.Add(item);
                                }
                            }
                            finally
                            {
                                TryReleaseComObject(sheetObject);
                            }
                        }
                    }
                    finally
                    {
                        TryReleaseComObject(sheets);
                        TryReleaseComObject(workbook);
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadSheets), exception);
            }
            finally
            {
                TryReleaseComObject(workbooks);
            }

            return result;
        }

        private static string ReadWorkbookActiveSheetName(Excel.Workbook workbook)
        {
            object activeSheet = null;
            try
            {
                activeSheet = workbook?.ActiveSheet;
                return (activeSheet as dynamic)?.Name as string;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ReadWorkbookActiveSheetName), exception);
                return null;
            }
            finally
            {
                TryReleaseComObject(activeSheet);
            }
        }

        private static IReadOnlyList<WorkbookSnapshot> UpdateWorkbookActivity(
            IReadOnlyList<WorkbookSnapshot> source,
            string activeWorkbookKey,
            int? activeWindowHandle)
        {
            if (source == null || source.Count == 0)
            {
                return Array.Empty<WorkbookSnapshot>();
            }

            List<WorkbookSnapshot> updated = null;
            for (var index = 0; index < source.Count; index++)
            {
                var item = source[index];
                var isActive = ExcelWorkbookIdentity.EqualsKey(item.Key, activeWorkbookKey);
                var primaryWindowHandle = isActive
                    ? activeWindowHandle ?? item.WindowHandle
                    : item.WindowHandle;

                if (updated == null)
                {
                    if (item.IsActive == isActive &&
                        item.WindowHandle == primaryWindowHandle)
                    {
                        continue;
                    }

                    updated = new List<WorkbookSnapshot>(source.Count);
                    for (var copyIndex = 0; copyIndex < index; copyIndex++)
                    {
                        updated.Add(source[copyIndex]);
                    }
                }

                updated.Add(item.With(isActive, primaryWindowHandle));
            }

            return updated ?? source;
        }

        private static IReadOnlyList<SheetSnapshot> UpdateSheetActivity(
            IReadOnlyList<SheetSnapshot> source,
            string activeWorkbookKey,
            string activeSheetName)
        {
            if (source == null || source.Count == 0)
            {
                return Array.Empty<SheetSnapshot>();
            }

            List<SheetSnapshot> updated = null;
            for (var index = 0; index < source.Count; index++)
            {
                var item = source[index];
                if (!ExcelWorkbookIdentity.EqualsKey(item.WorkbookKey, activeWorkbookKey))
                {
                    updated?.Add(item);
                    continue;
                }

                var isActive = string.Equals(item.Name, activeSheetName, StringComparison.OrdinalIgnoreCase);
                if (updated == null)
                {
                    if (item.IsActive == isActive)
                    {
                        continue;
                    }

                    updated = new List<SheetSnapshot>(source.Count);
                    for (var copyIndex = 0; copyIndex < index; copyIndex++)
                    {
                        updated.Add(source[copyIndex]);
                    }
                }

                updated.Add(item.WithIsActive(isActive));
            }

            return updated ?? source;
        }

        private static SheetSnapshot CreateSheetSnapshot(
            object sheetObject,
            string workbookKey,
            int index,
            string activeSheetName)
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

                return new SheetSnapshot(
                    workbookKey,
                    name,
                    index,
                    isVisible,
                    string.Equals(name, activeSheetName, StringComparison.OrdinalIgnoreCase));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(CreateSheetSnapshot), exception);
                return null;
            }
        }

        private static bool WorkbookListsEqual(
            IReadOnlyList<WorkbookSnapshot> left,
            IReadOnlyList<WorkbookSnapshot> right)
        {
            if (ReferenceEquals(left, right))
            {
                return true;
            }

            if (left == null || right == null || left.Count != right.Count)
            {
                return false;
            }

            for (var index = 0; index < left.Count; index++)
            {
                if (!left[index].EqualsSnapshot(right[index]))
                {
                    return false;
                }
            }

            return true;
        }

        private static bool SheetListsEqual(
            IReadOnlyList<SheetSnapshot> left,
            IReadOnlyList<SheetSnapshot> right)
        {
            if (ReferenceEquals(left, right))
            {
                return true;
            }

            if (left == null || right == null || left.Count != right.Count)
            {
                return false;
            }

            for (var index = 0; index < left.Count; index++)
            {
                if (!left[index].EqualsSnapshot(right[index]))
                {
                    return false;
                }
            }

            return true;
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
    }

    internal sealed class ExcelCatalogSnapshot
    {
        public static readonly ExcelCatalogSnapshot Empty = new ExcelCatalogSnapshot(
            new ActiveContextSnapshot(null, null, null, null),
            Array.Empty<WorkbookSnapshot>(),
            Array.Empty<SheetSnapshot>());

        public ExcelCatalogSnapshot(
            ActiveContextSnapshot activeContext,
            IReadOnlyList<WorkbookSnapshot> workbooks,
            IReadOnlyList<SheetSnapshot> sheets)
        {
            ActiveContext = activeContext ?? new ActiveContextSnapshot(null, null, null, null);
            Workbooks = workbooks ?? Array.Empty<WorkbookSnapshot>();
            Sheets = sheets ?? Array.Empty<SheetSnapshot>();
        }

        public ActiveContextSnapshot ActiveContext { get; }

        public IReadOnlyList<WorkbookSnapshot> Workbooks { get; }

        public IReadOnlyList<SheetSnapshot> Sheets { get; }

        public int? ActiveWindowHandle => ActiveContext.ActiveWindowHandle;

        public string ActiveWorkbookName => ActiveContext.ActiveWorkbookName;

        public string ActiveWorkbookKey => ActiveContext.ActiveWorkbookKey;

        public string ActiveSheetName => ActiveContext.ActiveSheetName;

        public bool IsEmpty => Workbooks.Count == 0 && Sheets.Count == 0 && !ActiveWindowHandle.HasValue;
    }

    internal sealed class ActiveContextSnapshot
    {
        public ActiveContextSnapshot(
            int? activeWindowHandle,
            string activeWorkbookName,
            string activeWorkbookKey,
            string activeSheetName)
        {
            ActiveWindowHandle = activeWindowHandle;
            ActiveWorkbookName = activeWorkbookName;
            ActiveWorkbookKey = activeWorkbookKey;
            ActiveSheetName = activeSheetName;
        }

        public int? ActiveWindowHandle { get; }

        public string ActiveWorkbookName { get; }

        public string ActiveWorkbookKey { get; }

        public string ActiveSheetName { get; }
    }

    internal sealed class WorkbookSnapshot
    {
        public WorkbookSnapshot(
            string name,
            string fullPath,
            string key,
            bool isActive,
            int? windowHandle = null,
            IReadOnlyList<int> windowHandles = null,
            IReadOnlyList<string> windowMonitorDeviceNames = null)
        {
            Name = name;
            FullPath = fullPath;
            Key = key;
            IsActive = isActive;
            WindowHandle = windowHandle;
            WindowHandles = windowHandles ?? Array.Empty<int>();
            WindowMonitorDeviceNames = windowMonitorDeviceNames ?? Array.Empty<string>();
        }

        public string Name { get; }

        public string FullPath { get; }

        public string Key { get; }

        public int? WindowHandle { get; }

        public IReadOnlyList<int> WindowHandles { get; }

        public IReadOnlyList<string> WindowMonitorDeviceNames { get; }

        public bool IsActive { get; }

        public WorkbookSnapshot With(bool isActive, int? primaryWindowHandle)
        {
            if (IsActive == isActive &&
                WindowHandle == primaryWindowHandle)
            {
                return this;
            }

            return new WorkbookSnapshot(
                Name,
                FullPath,
                Key,
                isActive,
                primaryWindowHandle,
                WindowHandles,
                WindowMonitorDeviceNames);
        }

        public bool EqualsSnapshot(WorkbookSnapshot other)
        {
            return other != null &&
                   string.Equals(Name, other.Name, StringComparison.Ordinal) &&
                   string.Equals(FullPath, other.FullPath, StringComparison.Ordinal) &&
                   ExcelWorkbookIdentity.EqualsKey(Key, other.Key) &&
                   WindowHandle == other.WindowHandle &&
                   (WindowHandles ?? Array.Empty<int>())
                       .SequenceEqual(other.WindowHandles ?? Array.Empty<int>()) &&
                   (WindowMonitorDeviceNames ?? Array.Empty<string>())
                       .SequenceEqual(
                           other.WindowMonitorDeviceNames ?? Array.Empty<string>(),
                           StringComparer.OrdinalIgnoreCase) &&
                   IsActive == other.IsActive;
        }
    }

    internal sealed class SheetSnapshot
    {
        public SheetSnapshot(string workbookKey, string name, int index, bool isVisible, bool isActive)
        {
            WorkbookKey = workbookKey;
            Name = name;
            Index = index;
            IsVisible = isVisible;
            IsActive = isActive;
        }

        public string WorkbookKey { get; }

        public string Name { get; }

        public int Index { get; }

        public bool IsVisible { get; }

        public bool IsActive { get; }

        public SheetSnapshot WithIsActive(bool isActive)
        {
            if (IsActive == isActive)
            {
                return this;
            }

            return new SheetSnapshot(WorkbookKey, Name, Index, IsVisible, isActive);
        }

        public bool EqualsSnapshot(SheetSnapshot other)
        {
            return other != null &&
                   ExcelWorkbookIdentity.EqualsKey(WorkbookKey, other.WorkbookKey) &&
                   string.Equals(Name, other.Name, StringComparison.Ordinal) &&
                   Index == other.Index &&
                   IsVisible == other.IsVisible &&
                   IsActive == other.IsActive;
        }
    }
}

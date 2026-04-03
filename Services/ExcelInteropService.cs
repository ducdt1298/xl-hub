using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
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

                WorkbookCatalogChanged?.Invoke(this, EventArgs.Empty);
                SheetCatalogChanged?.Invoke(this, EventArgs.Empty);
                ActiveWindowChanged?.Invoke(this, EventArgs.Empty);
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

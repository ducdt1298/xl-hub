using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows.Threading;
using XlSpeedUp.Models;
using XlSpeedUp.Services;

namespace XlSpeedUp.ViewModels
{
    internal sealed class NavigatorViewModel : BaseViewModel, IDisposable
    {
        private static readonly char[] InvalidSheetNameChars = { '\\', '/', '?', '*', '[', ']', ':' };

        private readonly ExcelInteropService _excelService;
        private readonly PaneStateService _paneStateService;
        private readonly Dispatcher _dispatcher;
        private WorkbookItem _activeWorkbook;
        private WorkbookItem _dragSourceWorkbook;
        private WorkbookItem _dropTargetWorkbook;
        private SheetItem _activeSheet;
        private SheetItem _editingSheet;
        private SheetItem _dragSourceSheet;
        private SheetItem _dropTargetSheet;
        private SheetItem _contextTargetSheet;
        private bool _showHiddenSheets;
        private bool _disposed;
        private string[] _allSheetNames = Array.Empty<string>();

        public NavigatorViewModel(ExcelInteropService excelService, PaneStateService paneStateService)
        {
            _excelService = excelService;
            _paneStateService = paneStateService;
            _dispatcher = Dispatcher.CurrentDispatcher;

            Workbooks = new ObservableCollection<WorkbookItem>();
            Sheets = new ObservableCollection<SheetItem>();

            SwitchWorkbookCommand = new RelayCommand(
                parameter => _excelService.ActivateWorkbook((parameter as WorkbookItem)?.Name),
                parameter => parameter is WorkbookItem);

            CloseWorkbookCommand = new RelayCommand(
                parameter => _excelService.CloseWorkbook((parameter as WorkbookItem)?.Name),
                parameter => parameter is WorkbookItem && CanCloseWorkbook);

            SwitchSheetCommand = new RelayCommand(
                parameter => _excelService.ActivateSheet((parameter as SheetItem)?.Name),
                parameter => parameter is SheetItem &&
                             _editingSheet == null &&
                             !(parameter as SheetItem).IsEditing);

            BeginRenameSheetCommand = new RelayCommand(
                parameter => BeginRenameSheet(parameter as SheetItem),
                parameter => parameter is SheetItem);

            DeleteSheetCommand = new RelayCommand(
                parameter => DeleteSheet(parameter as SheetItem),
                parameter => parameter is SheetItem);

            DuplicateSheetCommand = new RelayCommand(
                parameter => DuplicateSheet(parameter as SheetItem),
                parameter => parameter is SheetItem);

            ReloadCommand = new RelayCommand(_ => _excelService.QueueRefresh());

            _excelService.WorkbookCatalogChanged += OnWorkbookCatalogChanged;
            _excelService.SheetCatalogChanged += OnSheetCatalogChanged;
            _paneStateService.StateChanged += OnPaneStateChanged;

            _showHiddenSheets = _paneStateService.CurrentState.ShowHiddenSheets;
            RefreshWorkbooks();
            RefreshSheets();
        }

        public ObservableCollection<WorkbookItem> Workbooks { get; }

        public ObservableCollection<SheetItem> Sheets { get; }

        public RelayCommand SwitchWorkbookCommand { get; }

        public RelayCommand CloseWorkbookCommand { get; }

        public RelayCommand SwitchSheetCommand { get; }

        public RelayCommand BeginRenameSheetCommand { get; }

        public RelayCommand DeleteSheetCommand { get; }

        public RelayCommand DuplicateSheetCommand { get; }

        public RelayCommand ReloadCommand { get; }

        public WorkbookItem ActiveWorkbook
        {
            get => _activeWorkbook;
            private set => SetProperty(ref _activeWorkbook, value);
        }

        public SheetItem ActiveSheet
        {
            get => _activeSheet;
            private set => SetProperty(ref _activeSheet, value);
        }

        public bool ShowHiddenSheets
        {
            get => _showHiddenSheets;
            set
            {
                if (SetProperty(ref _showHiddenSheets, value))
                {
                    _paneStateService.UpdateShowHiddenSheets(value);
                    RefreshSheets();
                }
            }
        }

        public bool CanCloseWorkbook => Workbooks.Count > 1;

        public void RefreshWorkbooks()
        {
            if (_disposed)
            {
                return;
            }

            var items = ApplyWorkbookOrder(_excelService.GetAllWorkbooks());
            RunOnDispatcher(() =>
            {
                ClearWorkbookDragState();

                Workbooks.Clear();
                foreach (var item in items)
                {
                    Workbooks.Add(item);
                }

                ActiveWorkbook = Workbooks.FirstOrDefault(item => item.IsActive);
                SaveWorkbookOrder();
                OnPropertyChanged(nameof(CanCloseWorkbook));
                CloseWorkbookCommand.RaiseCanExecuteChanged();
            });
        }

        public void RefreshSheets()
        {
            if (_disposed)
            {
                return;
            }

            var allItems = _excelService.GetAllSheets(includeHiddenSheets: true);
            var visibleItems = ShowHiddenSheets
                ? allItems
                : allItems.Where(item => item.IsVisible).ToList();
            var allSheetNames = allItems.Select(item => item.Name).ToArray();

            RunOnDispatcher(() =>
            {
                ClearSheetEditState();
                ClearSheetDragState();
                SetContextTargetSheet(null);

                Sheets.Clear();
                foreach (var item in visibleItems)
                {
                    item.EditName = item.Name;
                    Sheets.Add(item);
                }

                _allSheetNames = allSheetNames;
                ActiveSheet = Sheets.FirstOrDefault(item => item.IsActive);
            });
        }

        public void MoveWorkbook(WorkbookItem sourceWorkbook, WorkbookItem targetWorkbook, bool insertAfterTarget)
        {
            if (sourceWorkbook == null || targetWorkbook == null || ReferenceEquals(sourceWorkbook, targetWorkbook))
            {
                ClearWorkbookDragState();
                return;
            }

            RunOnDispatcher(() =>
            {
                var oldIndex = Workbooks.IndexOf(sourceWorkbook);
                var targetIndex = Workbooks.IndexOf(targetWorkbook);
                if (oldIndex < 0 || targetIndex < 0)
                {
                    ClearWorkbookDragState();
                    return;
                }

                var insertIndex = insertAfterTarget ? targetIndex + 1 : targetIndex;
                if (oldIndex < insertIndex)
                {
                    insertIndex--;
                }

                if (insertIndex >= 0 && insertIndex < Workbooks.Count && oldIndex != insertIndex)
                {
                    Workbooks.Move(oldIndex, insertIndex);
                    ActiveWorkbook = Workbooks.FirstOrDefault(item => item.IsActive);
                    SaveWorkbookOrder();
                }

                ClearWorkbookDragState();
            });
        }

        public void BeginWorkbookDrag(WorkbookItem workbook)
        {
            ClearWorkbookDragState();

            if (workbook == null)
            {
                return;
            }

            _dragSourceWorkbook = workbook;
            workbook.IsDragSource = true;
        }

        public void UpdateWorkbookDropTarget(WorkbookItem workbook, bool insertAfterTarget)
        {
            if (ReferenceEquals(_dropTargetWorkbook, workbook) &&
                workbook != null &&
                workbook.IsDropInsertAfter == insertAfterTarget &&
                workbook.IsDropInsertBefore != insertAfterTarget)
            {
                return;
            }

            if (_dropTargetWorkbook != null)
            {
                _dropTargetWorkbook.IsDropInsertBefore = false;
                _dropTargetWorkbook.IsDropInsertAfter = false;
            }

            _dropTargetWorkbook = workbook;

            if (_dropTargetWorkbook != null && !ReferenceEquals(_dropTargetWorkbook, _dragSourceWorkbook))
            {
                _dropTargetWorkbook.IsDropInsertBefore = !insertAfterTarget;
                _dropTargetWorkbook.IsDropInsertAfter = insertAfterTarget;
            }
        }

        public void ClearWorkbookDragState()
        {
            if (_dragSourceWorkbook != null)
            {
                _dragSourceWorkbook.IsDragSource = false;
                _dragSourceWorkbook = null;
            }

            if (_dropTargetWorkbook != null)
            {
                _dropTargetWorkbook.IsDropInsertBefore = false;
                _dropTargetWorkbook.IsDropInsertAfter = false;
                _dropTargetWorkbook = null;
            }
        }

        public void MoveSheet(int oldIndex, int newIndex, bool insertAfterTarget)
        {
            ClearSheetDragState();
            _excelService.MoveSheet(oldIndex, newIndex, insertAfterTarget);
        }

        public void BeginRenameSheet(SheetItem sheet)
        {
            if (sheet == null)
            {
                return;
            }

            RunOnDispatcher(() =>
            {
                ClearSheetEditState();
                sheet.EditName = sheet.Name;
                sheet.RenameError = null;
                sheet.IsEditing = true;
                _editingSheet = sheet;
                SwitchSheetCommand.RaiseCanExecuteChanged();
            });
        }

        public bool TryCommitSheetRename(SheetItem sheet)
        {
            if (sheet == null || !sheet.IsEditing)
            {
                return false;
            }

            var nextName = (sheet.EditName ?? string.Empty).Trim();
            var error = ValidateSheetName(sheet.Name, nextName);
            if (!string.IsNullOrEmpty(error))
            {
                sheet.RenameError = error;
                return false;
            }

            sheet.RenameError = null;
            sheet.EditName = nextName;
            sheet.IsEditing = false;
            _editingSheet = null;
            SwitchSheetCommand.RaiseCanExecuteChanged();

            if (!string.Equals(sheet.Name, nextName, StringComparison.Ordinal))
            {
                _excelService.RenameSheet(sheet.Name, nextName);
            }

            return true;
        }

        public void CancelSheetRename(SheetItem sheet)
        {
            if (sheet == null)
            {
                return;
            }

            sheet.EditName = sheet.Name;
            sheet.RenameError = null;
            sheet.IsEditing = false;

            if (ReferenceEquals(_editingSheet, sheet))
            {
                _editingSheet = null;
            }

            SwitchSheetCommand.RaiseCanExecuteChanged();
        }

        public void DeleteSheet(SheetItem sheet)
        {
            if (sheet == null)
            {
                return;
            }

            ClearSheetEditState();
            ClearSheetDragState();
            SetContextTargetSheet(null);
            _excelService.DeleteSheet(sheet.Name);
        }

        public void DuplicateSheet(SheetItem sheet)
        {
            if (sheet == null)
            {
                return;
            }

            ClearSheetEditState();
            ClearSheetDragState();
            SetContextTargetSheet(null);
            _excelService.DuplicateSheet(sheet.Name);
        }

        public void BeginSheetDrag(SheetItem sheet)
        {
            ClearSheetDragState();

            if (sheet == null || sheet.IsEditing)
            {
                return;
            }

            _dragSourceSheet = sheet;
            sheet.IsDragSource = true;
        }

        public void UpdateSheetDropTarget(SheetItem sheet, bool insertAfterTarget)
        {
            if (ReferenceEquals(_dropTargetSheet, sheet) &&
                sheet != null &&
                sheet.IsDropInsertAfter == insertAfterTarget &&
                sheet.IsDropInsertBefore != insertAfterTarget)
            {
                return;
            }

            if (_dropTargetSheet != null)
            {
                _dropTargetSheet.IsDropTarget = false;
                _dropTargetSheet.IsDropInsertBefore = false;
                _dropTargetSheet.IsDropInsertAfter = false;
            }

            _dropTargetSheet = sheet;

            if (_dropTargetSheet != null && !ReferenceEquals(_dropTargetSheet, _dragSourceSheet))
            {
                _dropTargetSheet.IsDropTarget = true;
                _dropTargetSheet.IsDropInsertBefore = !insertAfterTarget;
                _dropTargetSheet.IsDropInsertAfter = insertAfterTarget;
            }
        }

        public void ClearSheetDragState()
        {
            if (_dragSourceSheet != null)
            {
                _dragSourceSheet.IsDragSource = false;
                _dragSourceSheet = null;
            }

            if (_dropTargetSheet != null)
            {
                _dropTargetSheet.IsDropTarget = false;
                _dropTargetSheet.IsDropInsertBefore = false;
                _dropTargetSheet.IsDropInsertAfter = false;
                _dropTargetSheet = null;
            }
        }

        public void SetContextTargetSheet(SheetItem sheet)
        {
            if (ReferenceEquals(_contextTargetSheet, sheet))
            {
                return;
            }

            if (_contextTargetSheet != null)
            {
                _contextTargetSheet.IsContextTarget = false;
            }

            _contextTargetSheet = sheet;

            if (_contextTargetSheet != null)
            {
                _contextTargetSheet.IsContextTarget = true;
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _excelService.WorkbookCatalogChanged -= OnWorkbookCatalogChanged;
            _excelService.SheetCatalogChanged -= OnSheetCatalogChanged;
            _paneStateService.StateChanged -= OnPaneStateChanged;
            SetContextTargetSheet(null);
        }

        private string ValidateSheetName(string currentName, string candidateName)
        {
            if (string.IsNullOrWhiteSpace(candidateName))
            {
                return "Sheet name is required.";
            }

            if (candidateName.Length > 31)
            {
                return "Sheet name must be 31 characters or fewer.";
            }

            if (candidateName.IndexOfAny(InvalidSheetNameChars) >= 0)
            {
                return "Sheet name cannot contain \\ / ? * [ ] :";
            }

            if (candidateName.StartsWith("'", StringComparison.Ordinal) ||
                candidateName.EndsWith("'", StringComparison.Ordinal))
            {
                return "Sheet name cannot start or end with an apostrophe.";
            }

            var isDuplicate = _allSheetNames.Any(name =>
                !string.Equals(name, currentName, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(name, candidateName, StringComparison.OrdinalIgnoreCase));

            if (isDuplicate)
            {
                return "A sheet with this name already exists.";
            }

            return null;
        }

        private void ClearSheetEditState()
        {
            if (_editingSheet == null)
            {
                return;
            }

            _editingSheet.EditName = _editingSheet.Name;
            _editingSheet.RenameError = null;
            _editingSheet.IsEditing = false;
            _editingSheet = null;
            SwitchSheetCommand.RaiseCanExecuteChanged();
        }

        private void OnWorkbookCatalogChanged(object sender, EventArgs e)
        {
            RefreshWorkbooks();
        }

        private void OnSheetCatalogChanged(object sender, EventArgs e)
        {
            RefreshSheets();
        }

        private void OnPaneStateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (e.ChangeKind == PaneStateChangeKind.WorkbookOrder)
            {
                RefreshWorkbooks();
                return;
            }

            if (e.ChangeKind != PaneStateChangeKind.ShowHiddenSheets)
            {
                return;
            }

            var showHidden = _paneStateService.CurrentState.ShowHiddenSheets;
            if (_showHiddenSheets != showHidden)
            {
                RunOnDispatcher(() =>
                {
                    _showHiddenSheets = showHidden;
                    OnPropertyChanged(nameof(ShowHiddenSheets));
                    RefreshSheets();
                });
            }
        }

        private void RunOnDispatcher(Action action)
        {
            if (_dispatcher.CheckAccess())
            {
                action();
                return;
            }

            _dispatcher.BeginInvoke(action);
        }

        private IReadOnlyList<WorkbookItem> ApplyWorkbookOrder(IReadOnlyList<WorkbookItem> items)
        {
            var savedOrder = _paneStateService.CurrentState.WorkbookOrder ?? Array.Empty<string>();
            if (savedOrder.Length == 0)
            {
                return items;
            }

            var orderIndexByKey = savedOrder
                .Select((key, index) => new { Key = key, Index = index })
                .GroupBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => group.First().Index,
                    StringComparer.OrdinalIgnoreCase);

            return items
                .Select((item, index) => new
                {
                    Item = item,
                    OriginalIndex = index,
                    OrderIndex = orderIndexByKey.TryGetValue(GetWorkbookOrderKey(item), out var orderIndex)
                        ? orderIndex
                        : int.MaxValue
                })
                .OrderBy(item => item.OrderIndex)
                .ThenBy(item => item.OriginalIndex)
                .Select(item => item.Item)
                .ToList();
        }

        private void SaveWorkbookOrder()
        {
            _paneStateService.UpdateWorkbookOrder(
                Workbooks
                    .Select(GetWorkbookOrderKey)
                    .Where(key => !string.IsNullOrWhiteSpace(key))
                    .ToArray());
        }

        private static string GetWorkbookOrderKey(WorkbookItem workbook)
        {
            if (workbook == null)
            {
                return null;
            }

            return string.IsNullOrWhiteSpace(workbook.FullPath)
                ? workbook.Name
                : workbook.FullPath;
        }
    }
}

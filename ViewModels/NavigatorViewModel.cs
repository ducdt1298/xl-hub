using System;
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

            var items = _excelService.GetAllWorkbooks();
            RunOnDispatcher(() =>
            {
                Workbooks.Clear();
                foreach (var item in items)
                {
                    Workbooks.Add(item);
                }

                ActiveWorkbook = Workbooks.FirstOrDefault(item => item.IsActive);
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

        public void MoveSheet(int oldIndex, int newIndex)
        {
            ClearSheetDragState();
            _excelService.MoveSheet(oldIndex, newIndex);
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

        public void UpdateSheetDropTarget(SheetItem sheet)
        {
            if (ReferenceEquals(_dropTargetSheet, sheet))
            {
                return;
            }

            if (_dropTargetSheet != null)
            {
                _dropTargetSheet.IsDropTarget = false;
            }

            _dropTargetSheet = sheet;

            if (_dropTargetSheet != null && !ReferenceEquals(_dropTargetSheet, _dragSourceSheet))
            {
                _dropTargetSheet.IsDropTarget = true;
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
    }
}

using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows.Threading;
using XlHub.Models;
using XlHub.Services;

namespace XlHub.ViewModels
{
    internal sealed class NavigatorViewModel : BaseViewModel, IDisposable
    {
        private const int MaxSheetNameLength = 31;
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
        private int? _windowHandle;
        private bool _isWindowActive = true;
        private bool _workbooksDirty;
        private bool _sheetsDirty;
        private int _totalWorkbookCount;
        private int _workbookGroupingVersion;
        private string[] _lastWorkbookOrderKeys = Array.Empty<string>();
        private string _lastWorkbookGroupingSignature;
        private string _pendingSyncKey;
        private bool _isSyncPairingMode;

        public NavigatorViewModel(
            ExcelInteropService excelService,
            PaneStateService paneStateService,
            WorkbookNotesStoreService notesStoreService,
            WorkspaceStoreService workspaceStoreService)
        {
            _excelService = excelService;
            _paneStateService = paneStateService;
            _dispatcher = Dispatcher.CurrentDispatcher;

            Workbooks = new ObservableCollection<WorkbookItem>();
            Sheets = new ObservableCollection<SheetItem>();
            Search = new SearchViewModel(_excelService);
            Notes = new NotesViewModel(_excelService, notesStoreService);
            Workspaces = new WorkspacesViewModel(_excelService, workspaceStoreService);

            SwitchWorkbookCommand = new RelayCommand(
                parameter =>
                {
                    var workbook = parameter as WorkbookItem;
                    _excelService.ActivateWorkbook(
                        workbook?.Key,
                        ResolvePreferredWorkbookWindowHandle(workbook));
                },
                parameter => parameter is WorkbookItem);

            CloseWorkbookCommand = new RelayCommand(
                parameter => _excelService.CloseWorkbook((parameter as WorkbookItem)?.Key),
                parameter => parameter is WorkbookItem && CanCloseWorkbook);

            RevealWorkbookInFileExplorerCommand = new RelayCommand(
                parameter => RevealWorkbookInFileExplorer(parameter as WorkbookItem),
                parameter => CanRevealWorkbookInFileExplorer(parameter as WorkbookItem));

            CopyWorkbookNameCommand = new RelayCommand(
                parameter => CopyWorkbookName(parameter as WorkbookItem),
                parameter => parameter is WorkbookItem wb && !string.IsNullOrEmpty(wb.Name));

            CopyWorkbookPathCommand = new RelayCommand(
                parameter => CopyWorkbookPath(parameter as WorkbookItem),
                parameter => CanCopyWorkbookPath(parameter as WorkbookItem));

            ToggleSyncCommand = new RelayCommand(
                parameter => ExecuteToggleSync(parameter as WorkbookItem),
                parameter => parameter is WorkbookItem);

            ToggleSyncPairingModeCommand = new RelayCommand(_ => ToggleSyncPairingMode());

            SwitchSheetCommand = new RelayCommand(
                parameter =>
                {
                    var sheet = parameter as SheetItem;
                    _excelService.ActivateSheet(sheet?.WorkbookKey, sheet?.Name, sheet?.Index ?? 0);
                },
                parameter => parameter is SheetItem &&
                             _editingSheet == null &&
                             !(parameter as SheetItem).IsEditing);

            _excelService.WorkbookCatalogChanged += OnWorkbookCatalogChanged;
            _excelService.SheetCatalogChanged += OnSheetCatalogChanged;
            _excelService.ActiveWindowChanged += OnActiveWindowChanged;
            _paneStateService.StateChanged += OnPaneStateChanged;

            _showHiddenSheets = _paneStateService.CurrentState.ShowHiddenSheets;
            RefreshWorkbooks();
            RefreshSheets();
        }

        public ObservableCollection<WorkbookItem> Workbooks { get; }

        public ObservableCollection<SheetItem> Sheets { get; }

        public RelayCommand SwitchWorkbookCommand { get; }

        public RelayCommand CloseWorkbookCommand { get; }

        public RelayCommand RevealWorkbookInFileExplorerCommand { get; }

        public RelayCommand CopyWorkbookNameCommand { get; }

        public RelayCommand CopyWorkbookPathCommand { get; }

        public RelayCommand ToggleSyncCommand { get; }

        public RelayCommand ToggleSyncPairingModeCommand { get; }

        public RelayCommand SwitchSheetCommand { get; }

        public SearchViewModel Search { get; }

        public NotesViewModel Notes { get; }

        public WorkspacesViewModel Workspaces { get; }

        public bool IsGroupedByMonitor =>
            _paneStateService?.CurrentState.WorkbookMonitorMode == WorkbookMonitorMode.GroupByMonitor;

        public int WorkbookGroupingVersion => _workbookGroupingVersion;

        public bool IsSyncPairingMode
        {
            get => _isSyncPairingMode;
            private set => SetProperty(ref _isSyncPairingMode, value);
        }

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

        public bool CanCloseWorkbook => _totalWorkbookCount > 0;

        public void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
            UpdateWindowActivationState(forceRefreshIfActive: true);
        }

        public void RefreshWorkbooks()
        {
            if (_disposed)
            {
                return;
            }

            var orderedItems = ApplyWorkbookOrder(_excelService.GetAllWorkbooks());
            var items = ApplyMonitorMode(orderedItems);
            ApplyWorkbookSyncState(items);
            var totalWorkbookCount = orderedItems?.Count ?? 0;
            var workbookOrderKeys = (orderedItems ?? Array.Empty<WorkbookItem>())
                .Select(GetWorkbookOrderKey)
                .Where(key => !string.IsNullOrWhiteSpace(key))
                .ToArray();

            RunOnDispatcher(() =>
            {
                _totalWorkbookCount = totalWorkbookCount;
                _lastWorkbookOrderKeys = workbookOrderKeys;
                var workbookSequenceChanged = SyncWorkbooks(items);
                if (workbookSequenceChanged)
                {
                    PersistWorkbookOrderIfChanged("workbook catalog refresh");
                }

                OnPropertyChanged(nameof(CanCloseWorkbook));
                CloseWorkbookCommand.RaiseCanExecuteChanged();
                ClearPendingSyncIfMissing();
                NotifyWorkbookGroupingMayHaveChanged(items);
            });
        }

        public void RefreshSheets()
        {
            if (_disposed)
            {
                return;
            }

            var localWorkbookKey = ResolveLocalWorkbookKey();
            var allItems = string.IsNullOrWhiteSpace(localWorkbookKey)
                ? _excelService.GetAllSheets(includeHiddenSheets: true)
                : _excelService.GetSheetsForWorkbook(localWorkbookKey, includeHiddenSheets: true);
            var visibleItems = ShowHiddenSheets
                ? allItems
                : allItems.Where(item => item.IsVisible).ToList();
            var allSheetNames = allItems.Select(item => item.Name).ToArray();

            RunOnDispatcher(() =>
            {
                SyncSheets(visibleItems);
                _allSheetNames = allSheetNames;
            });
        }

        public void MoveWorkbook(WorkbookItem sourceWorkbook, WorkbookItem targetWorkbook, bool insertAfterTarget)
        {
            if (!CanMoveWorkbook(sourceWorkbook, targetWorkbook))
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
                    PersistWorkbookMove(sourceWorkbook, targetWorkbook, insertAfterTarget, "navigator workbook reorder");
                }

                ClearWorkbookDragState();
            });
        }

        private void ExecuteToggleSync(WorkbookItem item)
        {
            if (item == null || string.IsNullOrWhiteSpace(item.Key))
            {
                return;
            }

            var currentGroups = _paneStateService.CurrentState.WorkbookSyncGroups ?? Array.Empty<WorkbookSyncGroup>();
            var existingGroup = currentGroups.FirstOrDefault(group => group.Contains(item.Key));
            if (existingGroup != null)
            {
                _paneStateService.UpdateWorkbookSyncGroups(
                    currentGroups.Where(group => !ReferenceEquals(group, existingGroup)).ToArray());
                ClearPendingSync();
                IsSyncPairingMode = false;
                return;
            }

            if (ExcelWorkbookIdentity.EqualsKey(_pendingSyncKey, item.Key))
            {
                ClearPendingSync();
                return;
            }

            if (!string.IsNullOrWhiteSpace(_pendingSyncKey))
            {
                if (!_excelService.CanSyncWorkbooks(_pendingSyncKey, item.Key))
                {
                    SetPendingSync(item.Key);
                    return;
                }

                var newGroups = currentGroups
                    .Where(group => !group.Contains(_pendingSyncKey) && !group.Contains(item.Key))
                    .Concat(new[] { new WorkbookSyncGroup(_pendingSyncKey, item.Key) })
                    .ToArray();
                _paneStateService.UpdateWorkbookSyncGroups(newGroups);
                ClearPendingSync();
                ApplyWorkbookSyncStateToOpenItems();
                IsSyncPairingMode = false;
                return;
            }

            SetPendingSync(item.Key);
        }

        private void ToggleSyncPairingMode()
        {
            if (IsSyncPairingMode)
            {
                ClearPendingSync();
                IsSyncPairingMode = false;
                return;
            }

            ClearPendingSync();
            IsSyncPairingMode = true;
        }

        private void SetPendingSync(string workbookKey)
        {
            ClearPendingSync();
            _pendingSyncKey = workbookKey;
            ApplyWorkbookSyncStateToOpenItems();
        }

        private void ClearPendingSync()
        {
            if (string.IsNullOrWhiteSpace(_pendingSyncKey))
            {
                return;
            }

            _pendingSyncKey = null;
            ApplyWorkbookSyncStateToOpenItems();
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
            if (!CanMoveWorkbook(_dragSourceWorkbook, workbook))
            {
                ClearWorkbookDropTarget();
                return;
            }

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

        public bool CanMoveWorkbook(WorkbookItem sourceWorkbook, WorkbookItem targetWorkbook)
        {
            if (sourceWorkbook == null ||
                targetWorkbook == null ||
                ReferenceEquals(sourceWorkbook, targetWorkbook))
            {
                return false;
            }

            var mode = _paneStateService.CurrentState.WorkbookMonitorMode;
            return mode != WorkbookMonitorMode.GroupByMonitor ||
                   string.Equals(
                       sourceWorkbook.MonitorLabel,
                       targetWorkbook.MonitorLabel,
                       StringComparison.Ordinal);
        }

        public void ClearWorkbookDragState()
        {
            if (_dragSourceWorkbook != null)
            {
                _dragSourceWorkbook.IsDragSource = false;
                _dragSourceWorkbook = null;
            }

            ClearWorkbookDropTarget();
        }

        private void ClearWorkbookDropTarget()
        {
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
            _excelService.MoveSheet(ActiveWorkbook?.Key, oldIndex, newIndex, insertAfterTarget);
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
                _excelService.RenameSheet(sheet.WorkbookKey, sheet.Name, nextName);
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
            _excelService.DeleteSheet(sheet.WorkbookKey, sheet.Name);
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
            _excelService.DuplicateSheet(sheet.WorkbookKey, sheet.Name);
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
                _dropTargetSheet.IsDropInsertBefore = false;
                _dropTargetSheet.IsDropInsertAfter = false;
            }

            _dropTargetSheet = sheet;

            if (_dropTargetSheet != null && !ReferenceEquals(_dropTargetSheet, _dragSourceSheet))
            {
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
            _excelService.ActiveWindowChanged -= OnActiveWindowChanged;
            _paneStateService.StateChanged -= OnPaneStateChanged;
            SetContextTargetSheet(null);
            Search.Dispose();
            Notes.Dispose();
            Workspaces.Dispose();
        }

        private bool CanRevealWorkbookInFileExplorer(WorkbookItem workbook)
        {
            return workbook != null &&
                   !string.IsNullOrWhiteSpace(workbook.FullPath) &&
                   Path.IsPathRooted(workbook.FullPath) &&
                   File.Exists(workbook.FullPath);
        }

        private void RevealWorkbookInFileExplorer(WorkbookItem workbook)
        {
            if (!CanRevealWorkbookInFileExplorer(workbook))
            {
                return;
            }

            try
            {
                Process.Start("explorer.exe", "/select,\"" + workbook.FullPath + "\"");
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(RevealWorkbookInFileExplorer), exception);
            }
        }

        private bool CanCopyWorkbookPath(WorkbookItem workbook)
        {
            return workbook != null &&
                   !string.IsNullOrWhiteSpace(workbook.FullPath) &&
                   Path.IsPathRooted(workbook.FullPath);
        }

        private void CopyWorkbookName(WorkbookItem workbook)
        {
            if (workbook == null || string.IsNullOrEmpty(workbook.Name))
            {
                return;
            }

            SetClipboardText(workbook.Name);
        }

        private void CopyWorkbookPath(WorkbookItem workbook)
        {
            if (!CanCopyWorkbookPath(workbook))
            {
                return;
            }

            SetClipboardText(workbook.FullPath);
        }

        private static void SetClipboardText(string text)
        {
            try
            {
                System.Windows.Clipboard.SetText(text);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SetClipboardText), exception);
            }
        }

        private int? ResolvePreferredWorkbookWindowHandle(WorkbookItem workbook)
        {
            if (workbook == null)
            {
                return null;
            }

            if (_windowHandle.HasValue)
            {
                var paneMonitor = MonitorHelper.GetMonitorDeviceName(_windowHandle.Value);
                if (!string.IsNullOrWhiteSpace(paneMonitor))
                {
                    var matchingWindowHandle = (workbook.WindowHandles ?? Array.Empty<int>())
                        .FirstOrDefault(handle =>
                            string.Equals(
                                MonitorHelper.GetMonitorDeviceName(handle),
                                paneMonitor,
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

        private string ResolveLocalWorkbookKey()
        {
            if (!_windowHandle.HasValue)
            {
                return null;
            }

            var paneMonitor = MonitorHelper.GetMonitorDeviceName(_windowHandle.Value);
            if (string.IsNullOrWhiteSpace(paneMonitor))
            {
                return null;
            }

            var allWorkbooks = _excelService.GetAllWorkbooks();
            var activeWorkbookOnMonitor = allWorkbooks.FirstOrDefault(workbook =>
                workbook.IsActive &&
                WorkbookIsOnMonitor(workbook, paneMonitor));
            if (activeWorkbookOnMonitor != null)
            {
                return activeWorkbookOnMonitor.Key;
            }

            return allWorkbooks
                .FirstOrDefault(workbook => WorkbookIsOnMonitor(workbook, paneMonitor))
                ?.Key;
        }

        private static bool WorkbookIsOnMonitor(WorkbookItem workbook, string monitorDeviceName)
        {
            return workbook != null &&
                   !string.IsNullOrWhiteSpace(monitorDeviceName) &&
                   (workbook.WindowHandles ?? Array.Empty<int>()).Any(handle =>
                       string.Equals(
                           MonitorHelper.GetMonitorDeviceName(handle),
                           monitorDeviceName,
                           StringComparison.OrdinalIgnoreCase));
        }

        private string ValidateSheetName(string currentName, string candidateName)
        {
            if (string.IsNullOrWhiteSpace(candidateName))
            {
                return "Sheet name is required.";
            }

            if (candidateName.Length > MaxSheetNameLength)
            {
                return $"Sheet name must be {MaxSheetNameLength} characters or fewer.";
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
            if (ShouldDeferWorkbookRefresh())
            {
                _workbooksDirty = true;
                _sheetsDirty = true;
                return;
            }

            RefreshWorkbooks();
            RefreshSheets();
        }

        private void OnSheetCatalogChanged(object sender, EventArgs e)
        {
            if (ShouldDeferNavigatorRefresh())
            {
                _sheetsDirty = true;
                return;
            }

            RefreshSheets();
        }

        private void OnActiveWindowChanged(object sender, EventArgs e)
        {
            UpdateWindowActivationState(forceRefreshIfActive: false);
        }

        private void OnPaneStateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (e.ChangeKind == PaneStateChangeKind.WorkbookMonitorMode)
            {
                RunOnDispatcher(() =>
                {
                    ClearWorkbookDragState();
                    _lastWorkbookGroupingSignature = null;
                    OnPropertyChanged(nameof(IsGroupedByMonitor));
                    RefreshWorkbooks();
                    RefreshSheets();
                });
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.WorkbookOrder)
            {
                if (ShouldDeferWorkbookRefresh())
                {
                    _workbooksDirty = true;
                    return;
                }

                RefreshWorkbooks();
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.WorkbookSyncGroups)
            {
                RunOnDispatcher(() =>
                {
                    ApplyWorkbookSyncStateToOpenItems();
                    ClearPendingSyncIfMissing();
                });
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

                    if (ShouldDeferNavigatorRefresh())
                    {
                        _sheetsDirty = true;
                        return;
                    }

                    RefreshSheets();
                });
            }
        }

        private bool ShouldDeferNavigatorRefresh()
        {
            return _windowHandle.HasValue && !_isWindowActive;
        }

        private bool ShouldDeferWorkbookRefresh()
        {
            return ShouldDeferNavigatorRefresh() &&
                   _paneStateService.CurrentState.WorkbookMonitorMode == WorkbookMonitorMode.All;
        }

        private void NotifyWorkbookGroupingMayHaveChanged(IReadOnlyList<WorkbookItem> items)
        {
            if (!IsGroupedByMonitor)
            {
                _lastWorkbookGroupingSignature = null;
                return;
            }

            var groupingSignature = BuildWorkbookGroupingSignature(items);
            if (string.Equals(_lastWorkbookGroupingSignature, groupingSignature, StringComparison.Ordinal))
            {
                return;
            }

            _lastWorkbookGroupingSignature = groupingSignature;
            _workbookGroupingVersion++;
            OnPropertyChanged(nameof(WorkbookGroupingVersion));
        }

        private void UpdateWindowActivationState(bool forceRefreshIfActive)
        {
            if (!_windowHandle.HasValue)
            {
                return;
            }

            var activeWindowHandle = _excelService.GetActiveWindowHandle();
            var isWindowActive = activeWindowHandle.HasValue &&
                                 activeWindowHandle.Value == _windowHandle.Value;
            var becameActive = !_isWindowActive && isWindowActive;
            _isWindowActive = isWindowActive;

            if (!_isWindowActive)
            {
                return;
            }

            if (forceRefreshIfActive || becameActive || _workbooksDirty)
            {
                RefreshWorkbooks();
                _workbooksDirty = false;
            }

            if (forceRefreshIfActive || becameActive || _sheetsDirty)
            {
                RefreshSheets();
                _sheetsDirty = false;
            }
        }

        private bool SyncWorkbooks(IReadOnlyList<WorkbookItem> items)
        {
            var canUpdateInPlace = CanUpdateWorkbooksInPlace(items);
            if (canUpdateInPlace)
            {
                UpdateWorkbooksInPlace(items);
            }
            else
            {
                RebuildWorkbooks(items);
            }

            ActiveWorkbook = Workbooks.FirstOrDefault(item => item.IsActive);
            return !canUpdateInPlace;
        }

        private bool CanUpdateWorkbooksInPlace(IReadOnlyList<WorkbookItem> items)
        {
            if (items == null || Workbooks.Count != items.Count)
            {
                return false;
            }

            for (var index = 0; index < items.Count; index++)
            {
                if (!ExcelWorkbookIdentity.EqualsKey(
                        GetWorkbookOrderKey(Workbooks[index]),
                        GetWorkbookOrderKey(items[index])))
                {
                    return false;
                }
            }

            return true;
        }

        private void ApplyWorkbookSyncState(IReadOnlyList<WorkbookItem> items)
        {
            var groups = _paneStateService.CurrentState.WorkbookSyncGroups ?? Array.Empty<WorkbookSyncGroup>();
            foreach (var item in items ?? Array.Empty<WorkbookItem>())
            {
                ApplyWorkbookSyncState(item, groups);
            }
        }

        private void ApplyWorkbookSyncStateToOpenItems()
        {
            var groups = _paneStateService.CurrentState.WorkbookSyncGroups ?? Array.Empty<WorkbookSyncGroup>();
            foreach (var item in Workbooks)
            {
                ApplyWorkbookSyncState(item, groups);
            }
        }

        private void ApplyWorkbookSyncState(WorkbookItem item, IReadOnlyList<WorkbookSyncGroup> groups)
        {
            if (item == null)
            {
                return;
            }

            item.SyncGroupIndex = null;
            for (var index = 0; index < (groups?.Count ?? 0); index++)
            {
                if (groups[index].Contains(item.Key))
                {
                    item.SyncGroupIndex = index % 8;
                    break;
                }
            }

            item.IsSyncPending = ExcelWorkbookIdentity.EqualsKey(item.Key, _pendingSyncKey);
        }

        private void ClearPendingSyncIfMissing()
        {
            if (string.IsNullOrWhiteSpace(_pendingSyncKey) ||
                Workbooks.Any(item => ExcelWorkbookIdentity.EqualsKey(item.Key, _pendingSyncKey)))
            {
                return;
            }

            _pendingSyncKey = null;
            IsSyncPairingMode = false;
            ApplyWorkbookSyncStateToOpenItems();
        }

        private void UpdateWorkbooksInPlace(IReadOnlyList<WorkbookItem> items)
        {
            for (var index = 0; index < items.Count; index++)
            {
                var existing = Workbooks[index];
                var next = items[index];
                existing.Name = next.Name;
                existing.FullPath = next.FullPath;
                existing.Key = next.Key;
                existing.WindowHandle = next.WindowHandle;
                existing.WindowHandles = next.WindowHandles;
                existing.MonitorLabel = next.MonitorLabel;
                existing.IsActive = next.IsActive;
                existing.IsMonitorActive = next.IsMonitorActive;
                existing.SyncGroupIndex = next.SyncGroupIndex;
                existing.IsSyncPending = next.IsSyncPending;
            }
        }

        private void RebuildWorkbooks(IReadOnlyList<WorkbookItem> items)
        {
            ClearWorkbookDragState();
            Workbooks.Clear();

            foreach (var item in items ?? Array.Empty<WorkbookItem>())
            {
                Workbooks.Add(item);
            }
        }

        private void SyncSheets(IReadOnlyList<SheetItem> visibleItems)
        {
            if (CanUpdateSheetsInPlace(visibleItems))
            {
                UpdateSheetsInPlace(visibleItems);
            }
            else
            {
                RebuildSheets(visibleItems);
            }

            ActiveSheet = Sheets.FirstOrDefault(item => item.IsActive);
        }

        private bool CanUpdateSheetsInPlace(IReadOnlyList<SheetItem> items)
        {
            if (items == null || Sheets.Count != items.Count)
            {
                return false;
            }

            for (var index = 0; index < items.Count; index++)
            {
                if (!ExcelWorkbookIdentity.EqualsKey(Sheets[index].WorkbookKey, items[index].WorkbookKey) ||
                    !string.Equals(Sheets[index].Name, items[index].Name, StringComparison.Ordinal))
                {
                    return false;
                }
            }

            return true;
        }

        private void UpdateSheetsInPlace(IReadOnlyList<SheetItem> items)
        {
            for (var index = 0; index < items.Count; index++)
            {
                var existing = Sheets[index];
                var next = items[index];
                existing.WorkbookKey = next.WorkbookKey;
                existing.Index = next.Index;
                existing.IsVisible = next.IsVisible;
                existing.IsActive = next.IsActive;

                if (!existing.IsEditing)
                {
                    existing.EditName = existing.Name;
                }
            }
        }

        private void RebuildSheets(IReadOnlyList<SheetItem> items)
        {
            ClearSheetEditState();
            ClearSheetDragState();
            SetContextTargetSheet(null);
            Sheets.Clear();

            foreach (var item in items ?? Array.Empty<SheetItem>())
            {
                item.EditName = item.Name;
                Sheets.Add(item);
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

        private IReadOnlyList<WorkbookItem> ApplyMonitorMode(IReadOnlyList<WorkbookItem> items)
        {
            var source = items ?? Array.Empty<WorkbookItem>();
            var mode = _paneStateService.CurrentState.WorkbookMonitorMode;
            IReadOnlyList<WorkbookItem> visibleItems = source;

            if (mode == WorkbookMonitorMode.CurrentMonitorOnly && _windowHandle.HasValue)
            {
                var paneMonitor = MonitorHelper.GetMonitorDeviceName(_windowHandle.Value);
                if (!string.IsNullOrWhiteSpace(paneMonitor))
                {
                    visibleItems = source
                        .Where(workbook =>
                            (workbook.WindowHandles ?? Array.Empty<int>())
                            .Any(handle =>
                                string.Equals(
                                    MonitorHelper.GetMonitorDeviceName(handle),
                                    paneMonitor,
                                    StringComparison.OrdinalIgnoreCase)))
                        .ToList();
                }
            }

            foreach (var workbook in visibleItems)
            {
                workbook.IsMonitorActive = mode == WorkbookMonitorMode.GroupByMonitor &&
                                           workbook.WindowHandle.HasValue &&
                                           MonitorHelper.IsWindowVisibleToUser(workbook.WindowHandle.Value);
                workbook.MonitorLabel = mode == WorkbookMonitorMode.GroupByMonitor
                    ? (workbook.WindowHandle.HasValue
                        ? MonitorHelper.GetMonitorLabel(workbook.WindowHandle.Value)
                        : MonitorHelper.UnknownMonitorLabel)
                    : null;
            }

            return visibleItems;
        }

        private void PersistWorkbookOrderIfChanged(string reason)
        {
            if (!TryGetWorkbookOrderSnapshotIfChanged(out var workbookOrder))
            {
                return;
            }

            ExcelInteropTrace.TraceDebug(
                $"Persisting workbook order after {reason}. count={workbookOrder.Length}.");
            _paneStateService.UpdateWorkbookOrder(workbookOrder);
        }

        private bool TryGetWorkbookOrderSnapshotIfChanged(out string[] workbookOrder)
        {
            var currentOrder = (_lastWorkbookOrderKeys ?? Array.Empty<string>())
                .Where(key => !string.IsNullOrWhiteSpace(key))
                .ToList();
            var savedOrder = _paneStateService.CurrentState.WorkbookOrder ?? Array.Empty<string>();

            if (WorkbookOrderMatchesState(currentOrder, savedOrder))
            {
                workbookOrder = null;
                return false;
            }

            workbookOrder = currentOrder.ToArray();
            return true;
        }

        private void PersistWorkbookMove(
            WorkbookItem sourceWorkbook,
            WorkbookItem targetWorkbook,
            bool insertAfterTarget,
            string reason)
        {
            var sourceKey = GetWorkbookOrderKey(sourceWorkbook);
            var targetKey = GetWorkbookOrderKey(targetWorkbook);
            if (string.IsNullOrWhiteSpace(sourceKey) || string.IsNullOrWhiteSpace(targetKey))
            {
                return;
            }

            var updatedOrder = (_lastWorkbookOrderKeys ?? Array.Empty<string>())
                .Where(key => !string.IsNullOrWhiteSpace(key))
                .ToList();
            var oldIndex = updatedOrder.FindIndex(key => ExcelWorkbookIdentity.EqualsKey(key, sourceKey));
            var targetIndex = updatedOrder.FindIndex(key => ExcelWorkbookIdentity.EqualsKey(key, targetKey));
            if (oldIndex < 0 || targetIndex < 0 || oldIndex == targetIndex)
            {
                return;
            }

            updatedOrder.RemoveAt(oldIndex);
            if (oldIndex < targetIndex)
            {
                targetIndex--;
            }

            var insertIndex = insertAfterTarget ? targetIndex + 1 : targetIndex;
            insertIndex = Math.Max(0, Math.Min(updatedOrder.Count, insertIndex));
            updatedOrder.Insert(insertIndex, sourceKey);

            var savedOrder = _paneStateService.CurrentState.WorkbookOrder ?? Array.Empty<string>();
            if (WorkbookOrderMatchesState(updatedOrder, savedOrder))
            {
                return;
            }

            _lastWorkbookOrderKeys = updatedOrder.ToArray();
            ExcelInteropTrace.TraceDebug(
                $"Persisting workbook order after {reason}. count={_lastWorkbookOrderKeys.Length}.");
            _paneStateService.UpdateWorkbookOrder(_lastWorkbookOrderKeys);
        }

        private static bool WorkbookOrderMatchesState(
            IReadOnlyList<string> currentOrder,
            IReadOnlyList<string> savedOrder)
        {
            var currentCount = currentOrder?.Count ?? 0;
            var currentIndex = 0;

            foreach (var savedKey in savedOrder ?? Array.Empty<string>())
            {
                if (string.IsNullOrWhiteSpace(savedKey))
                {
                    continue;
                }

                if (currentIndex >= currentCount ||
                    !ExcelWorkbookIdentity.EqualsKey(currentOrder[currentIndex], savedKey))
                {
                    return false;
                }

                currentIndex++;
            }

            return currentIndex == currentCount;
        }

        private static string GetWorkbookOrderKey(WorkbookItem workbook)
        {
            if (workbook == null)
            {
                return null;
            }

            return ExcelWorkbookIdentity.NormalizeKey(
                !string.IsNullOrWhiteSpace(workbook.Key)
                ? workbook.Key
                : (string.IsNullOrWhiteSpace(workbook.FullPath)
                    ? workbook.Name
                    : workbook.FullPath));
        }

        private static string BuildWorkbookGroupingSignature(IReadOnlyList<WorkbookItem> items)
        {
            return string.Join(
                "\u001e",
                (items ?? Array.Empty<WorkbookItem>()).Select(item =>
                    string.Concat(
                        GetWorkbookOrderKey(item) ?? string.Empty,
                        "\u001f",
                        item?.MonitorLabel ?? string.Empty)));
        }
    }
}

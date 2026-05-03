using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Threading;
using XlHub.Models;
using XlHub.Services;

namespace XlHub.ViewModels
{
    internal sealed class WorkspacesViewModel : BaseViewModel, IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly WorkspaceStoreService _workspaceStoreService;
        private readonly Dispatcher _dispatcher;

        private WorkspaceEntry _selectedWorkspace;
        private string _workspaceName;
        private bool _disposed;

        internal WorkspacesViewModel(
            ExcelInteropService excelService,
            WorkspaceStoreService workspaceStoreService)
        {
            _excelService = excelService ?? throw new ArgumentNullException(nameof(excelService));
            _workspaceStoreService = workspaceStoreService ?? throw new ArgumentNullException(nameof(workspaceStoreService));
            _dispatcher = Dispatcher.CurrentDispatcher;

            Workspaces = new ObservableCollection<WorkspaceEntry>();
            EditableWorkbooks = new ObservableCollection<WorkspaceWorkbookItem>();

            OpenSelectedWorkspaceCommand = new RelayCommand(
                _ => OpenSelectedWorkspace(),
                _ => SelectedWorkspace?.Workbooks?.Count > 0);

            SaveSelectedWorkspaceCommand = new RelayCommand(
                _ => SaveSelectedWorkspace(),
                _ => SelectedWorkspace != null);

            DeleteSelectedWorkspaceCommand = new RelayCommand(
                _ => DeleteSelectedWorkspace(),
                _ => SelectedWorkspace != null);

            _excelService.WorkbookCatalogChanged += OnWorkbookCatalogChanged;
            RefreshWorkspaceList(selectedId: null);
        }

        internal event EventHandler WorkspaceOpened;

        public ObservableCollection<WorkspaceEntry> Workspaces { get; }

        public ObservableCollection<WorkspaceWorkbookItem> EditableWorkbooks { get; }

        public RelayCommand OpenSelectedWorkspaceCommand { get; }

        public RelayCommand SaveSelectedWorkspaceCommand { get; }

        public RelayCommand DeleteSelectedWorkspaceCommand { get; }

        public WorkspaceEntry SelectedWorkspace
        {
            get => _selectedWorkspace;
            set
            {
                if (!SetProperty(ref _selectedWorkspace, value))
                {
                    return;
                }

                if (_selectedWorkspace == null)
                {
                    ClearDetail();
                }
                else
                {
                    LoadDetail(_selectedWorkspace);
                }

                OnPropertyChanged(nameof(HasSelectedWorkspace));
                RaiseCommandStateChanged();
            }
        }

        public string WorkspaceName
        {
            get => _workspaceName;
            set => SetProperty(ref _workspaceName, value);
        }

        public bool HasSelectedWorkspace => SelectedWorkspace != null;

        public bool HasWorkspaces => Workspaces.Count > 0;

        public string WorkspaceCountText => string.Format("{0} saved", Workspaces.Count);

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _excelService.WorkbookCatalogChanged -= OnWorkbookCatalogChanged;
        }

        internal void SaveWorkspaceEntry(WorkspaceEntry entry)
        {
            if (entry == null)
            {
                return;
            }

            try
            {
                _workspaceStoreService.Save(entry);
                RefreshWorkspaceList(entry.Id);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SaveWorkspaceEntry), exception);
                MessageBox.Show(
                    "Could not save this workspace right now.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        internal void RefreshWorkspaceList(string selectedId)
        {
            var nextSelectedId = selectedId ?? SelectedWorkspace?.Id;
            var workspaces = _workspaceStoreService.LoadAll()
                .OrderBy(item => item.Name, StringComparer.CurrentCultureIgnoreCase)
                .ToList();

            RunOnDispatcher(() =>
            {
                Workspaces.Clear();
                foreach (var workspace in workspaces)
                {
                    Workspaces.Add(workspace);
                }

                OnPropertyChanged(nameof(HasWorkspaces));
                OnPropertyChanged(nameof(WorkspaceCountText));

                var nextSelected = !string.IsNullOrWhiteSpace(nextSelectedId)
                    ? Workspaces.FirstOrDefault(item =>
                        string.Equals(item.Id, nextSelectedId, StringComparison.OrdinalIgnoreCase))
                    : null;

                SelectedWorkspace = nextSelected;
                if (nextSelected == null)
                {
                    ClearDetail();
                }
            });
        }

        private void OpenSelectedWorkspace()
        {
            var selected = SelectedWorkspace;
            if (selected?.Workbooks == null || selected.Workbooks.Count == 0)
            {
                return;
            }

            var missing = selected.Workbooks
                .Where(item => !File.Exists(item.FullPath))
                .Select(item => $"  {item.Name}")
                .ToList();

            if (missing.Count > 0)
            {
                MessageBox.Show(
                    "The following files could not be found:\n" + string.Join("\n", missing),
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }

            var openPaths = new HashSet<string>(
                (_excelService.GetAllWorkbooks() ?? Array.Empty<WorkbookItem>())
                .Where(item => HasWorkspacePath(item?.FullPath))
                .Select(item => NormalizePath(item.FullPath)),
                StringComparer.OrdinalIgnoreCase);

            var workbooksToOpen = selected.Workbooks
                .Where(item => HasWorkspacePath(item.FullPath) && File.Exists(item.FullPath))
                .GroupBy(item => NormalizePath(item.FullPath), StringComparer.OrdinalIgnoreCase)
                .Select(group => group.First())
                .Where(item => !openPaths.Contains(NormalizePath(item.FullPath)))
                .ToList();

            if (workbooksToOpen.Count == 0)
            {
                if (missing.Count == 0)
                {
                    MessageBox.Show(
                        "All workbooks in this workspace are already open.",
                        "XL Hub",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }

                return;
            }

            foreach (var workbook in workbooksToOpen)
            {
                _excelService.OpenWorkbookByPath(workbook.FullPath);
            }

            WorkspaceOpened?.Invoke(this, EventArgs.Empty);
        }

        private void SaveSelectedWorkspace()
        {
            var selected = SelectedWorkspace;
            if (selected == null)
            {
                return;
            }

            var newName = WorkspaceName?.Trim();
            if (string.IsNullOrEmpty(newName))
            {
                MessageBox.Show(
                    "Enter a name for this workspace.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            var checkedWorkbooks = EditableWorkbooks
                .Where(item => item.IsChecked)
                .Select(item => new WorkspaceWorkbookRef
                {
                    Name = item.Name,
                    FullPath = item.FullPath
                })
                .ToList();

            if (checkedWorkbooks.Count == 0)
            {
                MessageBox.Show(
                    "Select at least one workbook to include in the workspace.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            try
            {
                _workspaceStoreService.Save(new WorkspaceEntry
                {
                    Id = selected.Id,
                    Name = newName,
                    CreatedAtUtc = selected.CreatedAtUtc,
                    Workbooks = checkedWorkbooks
                });

                RefreshWorkspaceList(selected.Id);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SaveSelectedWorkspace), exception);
                MessageBox.Show(
                    "Could not save this workspace right now.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        private void DeleteSelectedWorkspace()
        {
            var selected = SelectedWorkspace;
            if (selected == null)
            {
                return;
            }

            var result = MessageBox.Show(
                $"Delete workspace \"{selected.Name}\"?",
                "XL Hub",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result != MessageBoxResult.Yes)
            {
                return;
            }

            try
            {
                _workspaceStoreService.Delete(selected.Id);
                RefreshWorkspaceList(selectedId: null);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(DeleteSelectedWorkspace), exception);
                MessageBox.Show(
                    "Could not delete this workspace right now.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        private void LoadDetail(
            WorkspaceEntry entry,
            IReadOnlyDictionary<string, bool> selectionOverrides = null)
        {
            WorkspaceName = entry?.Name ?? string.Empty;

            EditableWorkbooks.Clear();
            if (entry == null)
            {
                return;
            }

            var openWorkbooks = (_excelService.GetAllWorkbooks() ?? Array.Empty<WorkbookItem>())
                .Where(item => HasWorkspacePath(item?.FullPath))
                .GroupBy(item => NormalizePath(item.FullPath), StringComparer.OrdinalIgnoreCase)
                .Select(group => group.First())
                .ToList();

            var savedRefs = entry.Workbooks ?? new List<WorkspaceWorkbookRef>();
            var items = new List<WorkspaceWorkbookItem>();

            foreach (var workbook in openWorkbooks)
            {
                var normalizedPath = NormalizePath(workbook.FullPath);
                var inWorkspace = savedRefs.Any(item =>
                    string.Equals(item.FullPath, workbook.FullPath, StringComparison.OrdinalIgnoreCase));
                items.Add(new WorkspaceWorkbookItem
                {
                    Name = workbook.Name,
                    FullPath = workbook.FullPath,
                    IsChecked = ResolveCheckedState(selectionOverrides, normalizedPath, inWorkspace),
                    IsOpen = true,
                    IsMissing = false
                });
            }

            foreach (var workspaceWorkbook in savedRefs)
            {
                var isOpen = openWorkbooks.Any(workbook =>
                    string.Equals(workbook.FullPath, workspaceWorkbook.FullPath, StringComparison.OrdinalIgnoreCase));
                if (isOpen)
                {
                    continue;
                }

                var normalizedPath = NormalizePath(workspaceWorkbook.FullPath);
                items.Add(new WorkspaceWorkbookItem
                {
                    Name = workspaceWorkbook.Name,
                    FullPath = workspaceWorkbook.FullPath,
                    IsChecked = ResolveCheckedState(selectionOverrides, normalizedPath, true),
                    IsOpen = false,
                    IsMissing = !File.Exists(workspaceWorkbook.FullPath)
                });
            }

            foreach (var item in items)
            {
                EditableWorkbooks.Add(item);
            }
        }

        private void ClearDetail()
        {
            WorkspaceName = string.Empty;
            EditableWorkbooks.Clear();
        }

        private void OnWorkbookCatalogChanged(object sender, EventArgs e)
        {
            if (_disposed || SelectedWorkspace == null)
            {
                return;
            }

            var selectedId = SelectedWorkspace.Id;
            var selectionOverrides = SnapshotSelectionOverrides();

            RunOnDispatcher(() =>
            {
                var currentSelection = Workspaces.FirstOrDefault(item =>
                    string.Equals(item.Id, selectedId, StringComparison.OrdinalIgnoreCase));
                if (currentSelection == null)
                {
                    ClearDetail();
                    return;
                }

                LoadDetail(currentSelection, selectionOverrides);
            });
        }

        private Dictionary<string, bool> SnapshotSelectionOverrides()
        {
            return EditableWorkbooks
                .Where(item => HasWorkspacePath(item.FullPath))
                .GroupBy(item => NormalizePath(item.FullPath), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => group.First().IsChecked,
                    StringComparer.OrdinalIgnoreCase);
        }

        private void RaiseCommandStateChanged()
        {
            OpenSelectedWorkspaceCommand.RaiseCanExecuteChanged();
            SaveSelectedWorkspaceCommand.RaiseCanExecuteChanged();
            DeleteSelectedWorkspaceCommand.RaiseCanExecuteChanged();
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

        private static bool ResolveCheckedState(
            IReadOnlyDictionary<string, bool> selectionOverrides,
            string normalizedPath,
            bool defaultValue)
        {
            if (selectionOverrides != null &&
                !string.IsNullOrWhiteSpace(normalizedPath) &&
                selectionOverrides.TryGetValue(normalizedPath, out var isChecked))
            {
                return isChecked;
            }

            return defaultValue;
        }

        private static bool HasWorkspacePath(string fullPath)
        {
            return !string.IsNullOrWhiteSpace(fullPath) &&
                   Path.IsPathRooted(fullPath);
        }

        private static string NormalizePath(string fullPath)
        {
            if (string.IsNullOrWhiteSpace(fullPath))
            {
                return string.Empty;
            }

            try
            {
                return Path.GetFullPath(fullPath);
            }
            catch
            {
                return fullPath;
            }
        }

        internal sealed class WorkspaceWorkbookItem : BaseViewModel
        {
            private bool _isChecked;

            public string Name { get; set; }

            public string FullPath { get; set; }

            public bool IsOpen { get; set; }

            public bool IsMissing { get; set; }

            public bool IsChecked
            {
                get => _isChecked;
                set => SetProperty(ref _isChecked, value);
            }

            public string StatusLabel => IsMissing ? "Missing" : IsOpen ? "Open" : "Saved only";

            public string StatusHint => IsMissing
                ? "This workbook is saved in the workspace, but its file could not be found on disk."
                : IsOpen
                    ? "This workbook is currently open in Excel."
                    : "This workbook is saved in the workspace but is not currently open.";
        }
    }
}

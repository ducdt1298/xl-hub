using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using XlHub.Models;

namespace XlHub.UI
{
    public partial class WorkspacesManagerDialog : Window
    {
        private List<WorkspaceEntry> _workspaces;
        private List<WorkbookEditItem> _editItems;

        internal WorkspacesManagerDialog()
        {
            InitializeComponent();
            Loaded += WorkspacesManagerDialog_Loaded;
        }

        private void WorkspacesManagerDialog_Loaded(object sender, RoutedEventArgs e)
        {
            RefreshWorkspaceList(selectedId: null);
        }

        private void RefreshWorkspaceList(string selectedId)
        {
            _workspaces = AddInContext.WorkspaceStoreService?.LoadAll()
                          ?? new List<WorkspaceEntry>();
            _workspaces = _workspaces
                .OrderBy(w => w.Name, StringComparer.CurrentCultureIgnoreCase)
                .ToList();

            WorkspaceListBox.ItemsSource = null;
            WorkspaceListBox.ItemsSource = _workspaces;

            if (selectedId != null)
            {
                var toSelect = _workspaces.FirstOrDefault(w =>
                    string.Equals(w.Id, selectedId, StringComparison.OrdinalIgnoreCase));
                WorkspaceListBox.SelectedItem = toSelect;
            }

            if (WorkspaceListBox.SelectedItem == null)
            {
                ClearDetail();
            }
        }

        private void WorkspaceListBox_SelectionChanged(
            object sender,
            System.Windows.Controls.SelectionChangedEventArgs e)
        {
            var selected = WorkspaceListBox.SelectedItem as WorkspaceEntry;
            if (selected == null)
            {
                ClearDetail();
                return;
            }

            LoadDetail(selected);
        }

        private void LoadDetail(WorkspaceEntry entry)
        {
            DetailPanel.IsEnabled = true;
            NameBox.Text = entry.Name;

            var openWorkbooks = (AddInContext.ExcelService?.GetAllWorkbooks()
                                 ?? Array.Empty<WorkbookItem>())
                .Where(w => HasWorkspacePath(w?.FullPath))
                .ToList();

            var savedRefs = entry.Workbooks ?? new List<WorkspaceWorkbookRef>();
            var items = new List<WorkbookEditItem>();

            foreach (var wb in openWorkbooks)
            {
                var inWorkspace = savedRefs.Any(r =>
                    string.Equals(r.FullPath, wb.FullPath, StringComparison.OrdinalIgnoreCase));
                items.Add(new WorkbookEditItem
                {
                    Name = wb.Name,
                    FullPath = wb.FullPath,
                    IsChecked = inWorkspace,
                    IsOpen = true,
                    IsMissing = false
                });
            }

            foreach (var r in savedRefs)
            {
                var isOpen = openWorkbooks.Any(wb =>
                    string.Equals(wb.FullPath, r.FullPath, StringComparison.OrdinalIgnoreCase));
                if (!isOpen)
                {
                    items.Add(new WorkbookEditItem
                    {
                        Name = r.Name,
                        FullPath = r.FullPath,
                        IsChecked = true,
                        IsOpen = false,
                        IsMissing = !File.Exists(r.FullPath)
                    });
                }
            }

            _editItems = items;
            WorkbookCheckList.ItemsSource = _editItems;
        }

        private void ClearDetail()
        {
            DetailPanel.IsEnabled = false;
            NameBox.Text = string.Empty;
            _editItems = null;
            WorkbookCheckList.ItemsSource = null;
        }

        private void OpenButton_Click(object sender, RoutedEventArgs e)
        {
            var selected = WorkspaceListBox.SelectedItem as WorkspaceEntry;
            if (selected?.Workbooks == null || selected.Workbooks.Count == 0)
            {
                return;
            }

            var missing = selected.Workbooks
                .Where(r => !File.Exists(r.FullPath))
                .Select(r => $"  {r.Name}")
                .ToList();

            if (missing.Count > 0)
            {
                MessageBox.Show(
                    this,
                    "The following files could not be found:\n" + string.Join("\n", missing),
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }

            var excelService = AddInContext.ExcelService;
            var openPaths = new HashSet<string>(
                (excelService?.GetAllWorkbooks() ?? Array.Empty<WorkbookItem>())
                .Where(w => HasWorkspacePath(w?.FullPath))
                .Select(w => NormalizePath(w.FullPath)),
                StringComparer.OrdinalIgnoreCase);
            var workbooksToOpen = selected.Workbooks
                .Where(r => HasWorkspacePath(r.FullPath) && File.Exists(r.FullPath))
                .GroupBy(r => NormalizePath(r.FullPath), StringComparer.OrdinalIgnoreCase)
                .Select(group => group.First())
                .Where(r => !openPaths.Contains(NormalizePath(r.FullPath)))
                .ToList();

            if (workbooksToOpen.Count == 0)
            {
                if (missing.Count == 0)
                {
                    MessageBox.Show(
                        this,
                        "All workbooks in this workspace are already open.",
                        "XL Hub",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }

                return;
            }

            foreach (var wb in workbooksToOpen)
            {
                excelService?.OpenWorkbookByPath(wb.FullPath);
            }

            Close();
        }

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            var selected = WorkspaceListBox.SelectedItem as WorkspaceEntry;
            if (selected == null)
            {
                return;
            }

            var newName = NameBox.Text?.Trim();
            if (string.IsNullOrEmpty(newName))
            {
                MessageBox.Show(
                    this,
                    "Enter a name for this workspace.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                NameBox.Focus();
                return;
            }

            var checkedWorkbooks = (_editItems ?? new List<WorkbookEditItem>())
                .Where(i => i.IsChecked)
                .Select(i => new WorkspaceWorkbookRef { Name = i.Name, FullPath = i.FullPath })
                .ToList();

            if (checkedWorkbooks.Count == 0)
            {
                MessageBox.Show(
                    this,
                    "Select at least one workbook to include in the workspace.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            selected.Name = newName;
            selected.Workbooks = checkedWorkbooks;
            AddInContext.WorkspaceStoreService?.Save(selected);
            RefreshWorkspaceList(selectedId: selected.Id);
        }

        private void DeleteButton_Click(object sender, RoutedEventArgs e)
        {
            var selected = WorkspaceListBox.SelectedItem as WorkspaceEntry;
            if (selected == null)
            {
                return;
            }

            var result = MessageBox.Show(
                this,
                $"Delete workspace \"{selected.Name}\"?",
                "XL Hub",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result != MessageBoxResult.Yes)
            {
                return;
            }

            AddInContext.WorkspaceStoreService?.Delete(selected.Id);
            RefreshWorkspaceList(selectedId: null);
        }

        private void NewButton_Click(object sender, RoutedEventArgs e)
        {
            var openWorkbooks = AddInContext.ExcelService?.GetAllWorkbooks()
                                ?? Array.Empty<WorkbookItem>();

            var dialog = new SaveWorkspaceDialog(openWorkbooks);
            dialog.Owner = this;
            if (dialog.ShowDialog() == true && dialog.ResultEntry != null)
            {
                AddInContext.WorkspaceStoreService?.Save(dialog.ResultEntry);
                RefreshWorkspaceList(selectedId: dialog.ResultEntry.Id);
            }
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

        internal sealed class WorkbookEditItem
        {
            public string Name { get; set; }
            public string FullPath { get; set; }
            public bool IsChecked { get; set; }
            public bool IsOpen { get; set; }
            public bool IsMissing { get; set; }
            public string StatusLabel => IsMissing ? "Missing" : IsOpen ? "Open" : "Saved only";
            public string StatusHint => IsMissing
                ? "This workbook is saved in the workspace, but its file could not be found on disk."
                : IsOpen
                    ? "This workbook is currently open in Excel."
                    : "This workbook is saved in the workspace but is not currently open.";
        }
    }
}

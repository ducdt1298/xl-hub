using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using XlHub.Models;

namespace XlHub.UI
{
    public partial class SaveWorkspaceDialog : Window
    {
        private readonly List<WorkbookCheckItem> _items;

        internal SaveWorkspaceDialog(IEnumerable<WorkbookItem> openWorkbooks)
        {
            InitializeComponent();

            _items = (openWorkbooks ?? Array.Empty<WorkbookItem>())
                .Where(w => HasWorkspacePath(w?.FullPath))
                .Select(w => new WorkbookCheckItem
                {
                    Name = w.Name,
                    FullPath = w.FullPath,
                    IsChecked = true
                })
                .ToList();

            WorkbookList.ItemsSource = _items;
            NameBox.Focus();
        }

        internal WorkspaceEntry ResultEntry { get; private set; }

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            var name = NameBox.Text?.Trim();
            if (string.IsNullOrEmpty(name))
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

            var selected = _items.Where(i => i.IsChecked).ToList();
            if (selected.Count == 0)
            {
                MessageBox.Show(
                    this,
                    "Select at least one workbook to include in the workspace.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            ResultEntry = new WorkspaceEntry
            {
                Name = name,
                CreatedAtUtc = DateTime.UtcNow.ToString("o"),
                Workbooks = selected
                    .Select(i => new WorkspaceWorkbookRef
                    {
                        Name = i.Name,
                        FullPath = i.FullPath
                    })
                    .ToList()
            };

            DialogResult = true;
        }

        private static bool HasWorkspacePath(string fullPath)
        {
            return !string.IsNullOrWhiteSpace(fullPath) &&
                   Path.IsPathRooted(fullPath);
        }

        internal sealed class WorkbookCheckItem
        {
            public string Name { get; set; }
            public string FullPath { get; set; }
            public bool IsChecked { get; set; }
        }
    }
}

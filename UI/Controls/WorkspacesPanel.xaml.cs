using System;
using System.Windows;
using System.Windows.Controls;
using XlHub.Models;
using XlHub.ViewModels;

namespace XlHub.UI.Controls
{
    public partial class WorkspacesPanel : UserControl
    {
        private const double NarrowLayoutBreakpoint = 560;

        private bool _isNarrowLayout;

        public WorkspacesPanel()
        {
            InitializeComponent();
            Loaded += WorkspacesPanel_Loaded;
            SizeChanged += WorkspacesPanel_SizeChanged;
        }

        private void NewButton_Click(object sender, RoutedEventArgs e)
        {
            if (DataContext is not WorkspacesViewModel viewModel)
            {
                return;
            }

            IDisposable shortcutScope = null;
            try
            {
                shortcutScope = AddInContext.ExcelService?.SuspendWorkbookShortcuts();

                var openWorkbooks = AddInContext.ExcelService?.GetAllWorkbooks()
                                    ?? Array.Empty<WorkbookItem>();
                var dialog = new SaveWorkspaceDialog(openWorkbooks)
                {
                    Owner = Window.GetWindow(this)
                };

                if (dialog.ShowDialog() == true && dialog.ResultEntry != null)
                {
                    viewModel.SaveWorkspaceEntry(dialog.ResultEntry);
                }
            }
            finally
            {
                shortcutScope?.Dispose();
            }
        }

        private void WorkbookContextMenu_Closed(object sender, RoutedEventArgs e)
        {
            var contextMenu = sender as ContextMenu;
            var placementTarget = contextMenu?.PlacementTarget as DependencyObject;
            var listBoxItem = UiTreeHelper.FindAncestor<ListBoxItem>(placementTarget);
            if (listBoxItem != null)
            {
                listBoxItem.IsSelected = false;
            }

            WorkbookCheckList?.UnselectAll();
        }

        private void WorkspacesPanel_Loaded(object sender, RoutedEventArgs e)
        {
            ApplyResponsiveLayout();
        }

        private void WorkspacesPanel_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            if (Math.Abs(e.PreviousSize.Width - e.NewSize.Width) < 0.5)
            {
                return;
            }

            ApplyResponsiveLayout();
        }

        private void ApplyResponsiveLayout()
        {
            if (LayoutRoot == null)
            {
                return;
            }

            var shouldUseNarrowLayout = ActualWidth > 0 && ActualWidth < NarrowLayoutBreakpoint;
            if (shouldUseNarrowLayout == _isNarrowLayout &&
                TopPaneRow != null &&
                PaneSplitterRow != null &&
                BottomPaneRow != null)
            {
                return;
            }

            if (shouldUseNarrowLayout)
            {
                ApplyNarrowLayout();
            }
            else
            {
                ApplyWideLayout();
            }

            _isNarrowLayout = shouldUseNarrowLayout;
        }

        private void ApplyWideLayout()
        {
            TopPaneRow.Height = new GridLength(1, GridUnitType.Star);
            PaneSplitterRow.Height = new GridLength(0);
            BottomPaneRow.Height = new GridLength(0);

            LeftPaneColumn.Width = new GridLength(200);
            LeftPaneColumn.MinWidth = 160;
            PaneSplitterColumn.Width = new GridLength(6);
            RightPaneColumn.Width = new GridLength(1, GridUnitType.Star);
            RightPaneColumn.MinWidth = 280;

            Grid.SetRow(WorkspaceListPane, 0);
            Grid.SetColumn(WorkspaceListPane, 0);
            Grid.SetRowSpan(WorkspaceListPane, 3);
            Grid.SetColumnSpan(WorkspaceListPane, 1);

            Grid.SetRow(LayoutSplitter, 0);
            Grid.SetColumn(LayoutSplitter, 1);
            Grid.SetRowSpan(LayoutSplitter, 3);
            Grid.SetColumnSpan(LayoutSplitter, 1);
            LayoutSplitter.ResizeDirection = GridResizeDirection.Columns;
            LayoutSplitter.Width = 6;
            LayoutSplitter.Height = double.NaN;
            LayoutSplitter.HorizontalAlignment = HorizontalAlignment.Stretch;
            LayoutSplitter.VerticalAlignment = VerticalAlignment.Stretch;

            Grid.SetRow(WorkspaceDetailPane, 0);
            Grid.SetColumn(WorkspaceDetailPane, 2);
            Grid.SetRowSpan(WorkspaceDetailPane, 3);
            Grid.SetColumnSpan(WorkspaceDetailPane, 1);
        }

        private void ApplyNarrowLayout()
        {
            TopPaneRow.Height = new GridLength(1, GridUnitType.Star);
            PaneSplitterRow.Height = new GridLength(6);
            BottomPaneRow.Height = new GridLength(2, GridUnitType.Star);

            LeftPaneColumn.Width = new GridLength(1, GridUnitType.Star);
            LeftPaneColumn.MinWidth = 0;
            PaneSplitterColumn.Width = new GridLength(0);
            RightPaneColumn.Width = new GridLength(0);
            RightPaneColumn.MinWidth = 0;

            Grid.SetRow(WorkspaceListPane, 0);
            Grid.SetColumn(WorkspaceListPane, 0);
            Grid.SetRowSpan(WorkspaceListPane, 1);
            Grid.SetColumnSpan(WorkspaceListPane, 3);

            Grid.SetRow(LayoutSplitter, 1);
            Grid.SetColumn(LayoutSplitter, 0);
            Grid.SetRowSpan(LayoutSplitter, 1);
            Grid.SetColumnSpan(LayoutSplitter, 3);
            LayoutSplitter.ResizeDirection = GridResizeDirection.Rows;
            LayoutSplitter.Width = double.NaN;
            LayoutSplitter.Height = 6;
            LayoutSplitter.HorizontalAlignment = HorizontalAlignment.Stretch;
            LayoutSplitter.VerticalAlignment = VerticalAlignment.Stretch;

            Grid.SetRow(WorkspaceDetailPane, 2);
            Grid.SetColumn(WorkspaceDetailPane, 0);
            Grid.SetRowSpan(WorkspaceDetailPane, 1);
            Grid.SetColumnSpan(WorkspaceDetailPane, 3);
        }
    }
}

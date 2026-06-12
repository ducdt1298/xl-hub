using System;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using XlHub.Models;
using XlHub.Services;
using XlHub.ViewModels;

namespace XlHub.UI.Controls
{
    public partial class WorkbookListPanel : UserControl
    {
        private Point _dragStartPoint;
        private WorkbookItem _draggedWorkbook;
        private bool _dragInProgress;

        public WorkbookListPanel()
        {
            InitializeComponent();
            DataContextChanged += WorkbookListPanel_DataContextChanged;
            Loaded += WorkbookListPanel_Loaded;
            Unloaded += WorkbookListPanel_Unloaded;
        }

        private void DragHandle_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            _dragStartPoint = e.GetPosition(WorkbookListBox);
            _draggedWorkbook = (sender as FrameworkElement)?.DataContext as WorkbookItem;
            _dragInProgress = false;
            e.Handled = true;
        }

        private void DragHandle_MouseMove(object sender, MouseEventArgs e)
        {
            if (e.LeftButton != MouseButtonState.Pressed ||
                _draggedWorkbook == null ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                return;
            }

            var currentPoint = e.GetPosition(WorkbookListBox);
            var delta = currentPoint - _dragStartPoint;
            if (Math.Abs(delta.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(delta.Y) < SystemParameters.MinimumVerticalDragDistance)
            {
                return;
            }

            _dragInProgress = true;
            viewModel.BeginWorkbookDrag(_draggedWorkbook);
            DragDrop.DoDragDrop(WorkbookListBox, _draggedWorkbook, DragDropEffects.Move);
            _dragInProgress = false;
            _draggedWorkbook = null;
            viewModel.ClearWorkbookDragState();
            e.Handled = true;
        }

        private void WorkbookListBox_DragOver(object sender, DragEventArgs e)
        {
            if (!(DataContext is NavigatorViewModel viewModel) ||
                !e.Data.GetDataPresent(typeof(WorkbookItem)))
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var targetItem = UiTreeHelper.FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetWorkbook = targetItem?.DataContext as WorkbookItem;
            var sourceWorkbook = e.Data.GetData(typeof(WorkbookItem)) as WorkbookItem;
            if (!viewModel.CanMoveWorkbook(sourceWorkbook, targetWorkbook))
            {
                viewModel.UpdateWorkbookDropTarget(null, false);
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var insertAfterTarget = targetItem != null &&
                                    e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2;
            viewModel.UpdateWorkbookDropTarget(targetWorkbook, insertAfterTarget);

            e.Effects = DragDropEffects.Move;
            e.Handled = true;
        }

        private void WorkbookListBox_DragLeave(object sender, DragEventArgs e)
        {
            if (DataContext is NavigatorViewModel viewModel &&
                !WorkbookListBox.IsMouseOver)
            {
                viewModel.UpdateWorkbookDropTarget(null, false);
            }
        }

        private void WorkbookListBox_Drop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(typeof(WorkbookItem)) ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var sourceWorkbook = (WorkbookItem)e.Data.GetData(typeof(WorkbookItem));
            var targetItem = UiTreeHelper.FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetWorkbook = targetItem?.DataContext as WorkbookItem;
            var insertAfterTarget = targetItem != null &&
                                    e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2;

            if (sourceWorkbook == null ||
                targetWorkbook == null ||
                !viewModel.CanMoveWorkbook(sourceWorkbook, targetWorkbook))
            {
                e.Effects = DragDropEffects.None;
            }
            else
            {
                viewModel.MoveWorkbook(sourceWorkbook, targetWorkbook, insertAfterTarget);
            }

            viewModel.ClearWorkbookDragState();
            e.Handled = true;
        }

        private void WorkbookListBox_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (_dragInProgress ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                return;
            }

            var originalSource = e.OriginalSource as DependencyObject;
            if (UiTreeHelper.FindAncestor<Button>(originalSource) != null)
            {
                return;
            }

            var listBoxItem = UiTreeHelper.FindAncestor<ListBoxItem>(originalSource);
            if (listBoxItem == null)
            {
                ExcelInteropTrace.TraceDebug("Workbook panel click did not resolve a workbook row.");
                return;
            }

            if (listBoxItem?.DataContext is WorkbookItem workbookItem &&
                viewModel.IsSyncPairingMode &&
                viewModel.ToggleSyncCommand.CanExecute(workbookItem))
            {
                viewModel.ToggleSyncCommand.Execute(workbookItem);
                e.Handled = true;
                return;
            }

            if (listBoxItem?.DataContext is WorkbookItem workbookItemToSwitch &&
                viewModel.SwitchWorkbookCommand.CanExecute(workbookItemToSwitch))
            {
                viewModel.SwitchWorkbookCommand.Execute(workbookItemToSwitch);
            }
        }

        private void SaveWorkspaceButton_Click(object sender, RoutedEventArgs e)
        {
            var vm = DataContext as NavigatorViewModel;
            if (vm == null)
            {
                return;
            }

            IDisposable shortcutScope = null;
            try
            {
                shortcutScope = AddInContext.ExcelService?.SuspendWorkbookShortcuts();
                var dialog = new SaveWorkspaceDialog(vm.Workbooks);
                dialog.Owner = Window.GetWindow(this);
                if (dialog.ShowDialog() == true && dialog.ResultEntry != null)
                {
                    AddInContext.WorkspaceStoreService?.Save(dialog.ResultEntry);
                }
            }
            finally
            {
                shortcutScope?.Dispose();
            }
        }

        private void RevealInFileExplorerMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is not WorkbookItem workbookItem ||
                DataContext is not NavigatorViewModel viewModel ||
                viewModel.RevealWorkbookInFileExplorerCommand == null ||
                !viewModel.RevealWorkbookInFileExplorerCommand.CanExecute(workbookItem))
            {
                return;
            }

            viewModel.RevealWorkbookInFileExplorerCommand.Execute(workbookItem);
            e.Handled = true;
        }

        private void CopyWorkbookNameMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is not WorkbookItem workbookItem ||
                DataContext is not NavigatorViewModel viewModel ||
                viewModel.CopyWorkbookNameCommand == null ||
                !viewModel.CopyWorkbookNameCommand.CanExecute(workbookItem))
            {
                return;
            }

            viewModel.CopyWorkbookNameCommand.Execute(workbookItem);
            e.Handled = true;
        }

        private void CopyWorkbookPathMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is not WorkbookItem workbookItem ||
                DataContext is not NavigatorViewModel viewModel ||
                viewModel.CopyWorkbookPathCommand == null ||
                !viewModel.CopyWorkbookPathCommand.CanExecute(workbookItem))
            {
                return;
            }

            viewModel.CopyWorkbookPathCommand.Execute(workbookItem);
            e.Handled = true;
        }

        private void WorkbookListPanel_DataContextChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            if (e.OldValue is NavigatorViewModel oldViewModel)
            {
                oldViewModel.PropertyChanged -= ViewModel_PropertyChanged;
            }

            if (e.NewValue is NavigatorViewModel newViewModel)
            {
                SubscribeToViewModel(newViewModel);
                Dispatcher.BeginInvoke(new Action(() => UpdateGrouping(newViewModel.IsGroupedByMonitor)));
            }
            else
            {
                Dispatcher.BeginInvoke(new Action(() => UpdateGrouping(grouped: false)));
            }
        }

        private void WorkbookListPanel_Loaded(object sender, RoutedEventArgs e)
        {
            if (DataContext is NavigatorViewModel viewModel)
            {
                SubscribeToViewModel(viewModel);
                Dispatcher.BeginInvoke(new Action(() => UpdateGrouping(viewModel.IsGroupedByMonitor)));
            }
        }

        private void WorkbookListPanel_Unloaded(object sender, RoutedEventArgs e)
        {
            if (DataContext is NavigatorViewModel viewModel)
            {
                viewModel.PropertyChanged -= ViewModel_PropertyChanged;
            }
        }

        private void ViewModel_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (!(sender is NavigatorViewModel viewModel))
            {
                return;
            }

            if (e.PropertyName == nameof(NavigatorViewModel.IsGroupedByMonitor))
            {
                Dispatcher.BeginInvoke(new Action(() => UpdateGrouping(viewModel.IsGroupedByMonitor)));
            }
            else if (e.PropertyName == nameof(NavigatorViewModel.WorkbookGroupingVersion) &&
                     viewModel.IsGroupedByMonitor)
            {
                Dispatcher.BeginInvoke(new Action(RefreshGrouping));
            }
        }

        private void UpdateGrouping(bool grouped)
        {
            var view = CollectionViewSource.GetDefaultView(WorkbookListBox.ItemsSource);
            if (view?.GroupDescriptions == null)
            {
                return;
            }

            using (view.DeferRefresh())
            {
                view.GroupDescriptions.Clear();
                if (grouped)
                {
                    view.GroupDescriptions.Add(new PropertyGroupDescription(nameof(WorkbookItem.MonitorLabel)));
                }
            }
        }

        private void RefreshGrouping()
        {
            var view = CollectionViewSource.GetDefaultView(WorkbookListBox.ItemsSource);
            if (view?.GroupDescriptions == null)
            {
                return;
            }

            if (view.GroupDescriptions.Count == 0)
            {
                UpdateGrouping(grouped: true);
                return;
            }

            view.Refresh();
        }

        private void SubscribeToViewModel(NavigatorViewModel viewModel)
        {
            viewModel.PropertyChanged -= ViewModel_PropertyChanged;
            viewModel.PropertyChanged += ViewModel_PropertyChanged;
        }
    }
}

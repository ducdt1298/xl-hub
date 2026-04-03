using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using XlSpeedUp.Models;
using XlSpeedUp.ViewModels;

namespace XlSpeedUp.UI.Controls
{
    public partial class WorkbookListPanel : UserControl
    {
        private Point _dragStartPoint;
        private WorkbookItem _draggedWorkbook;
        private bool _dragInProgress;

        public WorkbookListPanel()
        {
            InitializeComponent();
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

            var targetItem = FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetWorkbook = targetItem?.DataContext as WorkbookItem;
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
                return;
            }

            var sourceWorkbook = (WorkbookItem)e.Data.GetData(typeof(WorkbookItem));
            var targetItem = FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetWorkbook = targetItem?.DataContext as WorkbookItem;
            var insertAfterTarget = targetItem != null &&
                                    e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2;

            if (sourceWorkbook != null && targetWorkbook != null &&
                !ReferenceEquals(sourceWorkbook, targetWorkbook))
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

            if (FindAncestor<Button>(e.OriginalSource as DependencyObject) != null)
            {
                return;
            }

            var listBoxItem = FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            if (listBoxItem?.DataContext is WorkbookItem workbookItem &&
                viewModel.SwitchWorkbookCommand.CanExecute(workbookItem))
            {
                viewModel.SwitchWorkbookCommand.Execute(workbookItem);
            }
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            e.Handled = true;
        }

        private static T FindAncestor<T>(DependencyObject current) where T : DependencyObject
        {
            while (current != null)
            {
                if (current is T target)
                {
                    return target;
                }

                current = VisualTreeHelper.GetParent(current);
            }

            return null;
        }
    }
}

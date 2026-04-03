using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using XlSpeedUp.Models;
using XlSpeedUp.ViewModels;

namespace XlSpeedUp.UI.Controls
{
    public partial class SheetListPanel : UserControl
    {
        private Point _dragStartPoint;
        private SheetItem _draggedSheet;
        private bool _dragInProgress;

        public SheetListPanel()
        {
            InitializeComponent();
        }

        private void DragHandle_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            _dragStartPoint = e.GetPosition(SheetListBox);
            _draggedSheet = (sender as FrameworkElement)?.DataContext as SheetItem;
            _dragInProgress = false;
        }

        private void DragHandle_MouseMove(object sender, MouseEventArgs e)
        {
            if (e.LeftButton != MouseButtonState.Pressed ||
                _draggedSheet == null ||
                _draggedSheet.IsEditing ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                return;
            }

            var currentPoint = e.GetPosition(SheetListBox);
            var delta = currentPoint - _dragStartPoint;
            if (Math.Abs(delta.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(delta.Y) < SystemParameters.MinimumVerticalDragDistance)
            {
                return;
            }

            _dragInProgress = true;
            viewModel.BeginSheetDrag(_draggedSheet);
            DragDrop.DoDragDrop(SheetListBox, _draggedSheet, DragDropEffects.Move);
            _dragInProgress = false;
            _draggedSheet = null;
            viewModel.ClearSheetDragState();
        }

        private void SheetListBox_DragOver(object sender, DragEventArgs e)
        {
            if (!(DataContext is NavigatorViewModel viewModel) ||
                !e.Data.GetDataPresent(typeof(SheetItem)))
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var targetItem = FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetSheet = targetItem?.DataContext as SheetItem;
            var insertAfterTarget = targetItem != null &&
                                    e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2;
            viewModel.UpdateSheetDropTarget(targetSheet, insertAfterTarget);

            e.Effects = DragDropEffects.Move;
            e.Handled = true;
        }

        private void SheetListBox_DragLeave(object sender, DragEventArgs e)
        {
            if (DataContext is NavigatorViewModel viewModel &&
                !SheetListBox.IsMouseOver)
            {
                viewModel.UpdateSheetDropTarget(null, false);
            }
        }

        private void SheetListBox_Drop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(typeof(SheetItem)) ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                return;
            }

            var sourceSheet = (SheetItem)e.Data.GetData(typeof(SheetItem));
            var targetItem = FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetSheet = targetItem?.DataContext as SheetItem;
            var insertAfterTarget = targetItem != null &&
                                    e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2;

            if (sourceSheet != null && targetSheet != null && sourceSheet.Index != targetSheet.Index)
            {
                viewModel.MoveSheet(sourceSheet.Index, targetSheet.Index, insertAfterTarget);
            }

            viewModel.ClearSheetDragState();
            e.Handled = true;
        }

        private void SheetListBox_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (_dragInProgress ||
                !(DataContext is NavigatorViewModel viewModel) ||
                FindAncestor<TextBox>(e.OriginalSource as DependencyObject) != null)
            {
                return;
            }

            var listBoxItem = FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            if (listBoxItem?.DataContext is SheetItem sheetItem &&
                viewModel.SwitchSheetCommand.CanExecute(sheetItem))
            {
                viewModel.SwitchSheetCommand.Execute(sheetItem);
            }
        }

        private void SheetRow_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount < 2 ||
                !(sender is FrameworkElement element) ||
                !(element.DataContext is SheetItem sheet) ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                return;
            }

            viewModel.BeginRenameSheet(sheet);
            FocusSheetEditor(sheet);
            e.Handled = true;
        }

        private void RenameSheetMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (!(sender is FrameworkElement element) ||
                !(element.DataContext is SheetItem sheet) ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                return;
            }

            viewModel.BeginRenameSheet(sheet);
            FocusSheetEditor(sheet);
        }

        private void DeleteSheetMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is SheetItem sheet &&
                DataContext is NavigatorViewModel viewModel)
            {
                viewModel.DeleteSheet(sheet);
            }
        }

        private void DuplicateSheetMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is SheetItem sheet &&
                DataContext is NavigatorViewModel viewModel)
            {
                viewModel.DuplicateSheet(sheet);
            }
        }

        private void SheetContextMenu_Opened(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is SheetItem sheet &&
                DataContext is NavigatorViewModel viewModel)
            {
                viewModel.SetContextTargetSheet(sheet);
            }
        }

        private void SheetContextMenu_Closed(object sender, RoutedEventArgs e)
        {
            if (DataContext is NavigatorViewModel viewModel)
            {
                viewModel.SetContextTargetSheet(null);
            }
        }

        private void SheetNameEditor_Loaded(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is SheetItem sheet &&
                sheet.IsEditing)
            {
                FocusTextBox(sender as TextBox);
            }
        }

        private void SheetNameEditor_KeyDown(object sender, KeyEventArgs e)
        {
            if (!(sender is TextBox textBox) ||
                !(textBox.DataContext is SheetItem sheet) ||
                !(DataContext is NavigatorViewModel viewModel))
            {
                return;
            }

            if (e.Key == Key.Enter)
            {
                if (!viewModel.TryCommitSheetRename(sheet))
                {
                    FocusTextBox(textBox);
                }

                e.Handled = true;
            }
            else if (e.Key == Key.Escape)
            {
                viewModel.CancelSheetRename(sheet);
                e.Handled = true;
            }
        }

        private void SheetNameEditor_LostKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
        {
            if (!(sender is TextBox textBox) ||
                !(textBox.DataContext is SheetItem sheet) ||
                !(DataContext is NavigatorViewModel viewModel) ||
                !sheet.IsEditing)
            {
                return;
            }

            if (!viewModel.TryCommitSheetRename(sheet))
            {
                Dispatcher.BeginInvoke(
                    new Action(() => FocusTextBox(textBox)),
                    DispatcherPriority.Background);
            }
        }

        private void FocusSheetEditor(SheetItem sheet)
        {
            Dispatcher.BeginInvoke(
                new Action(() =>
                {
                    var item = SheetListBox.ItemContainerGenerator.ContainerFromItem(sheet) as ListBoxItem;
                    if (item == null)
                    {
                        return;
                    }

                    var editor = FindDescendant<TextBox>(item);
                    FocusTextBox(editor);
                }),
                DispatcherPriority.Background);
        }

        private static void FocusTextBox(TextBox textBox)
        {
            if (textBox == null || !textBox.IsVisible)
            {
                return;
            }

            textBox.Focus();
            textBox.SelectAll();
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

        private static T FindDescendant<T>(DependencyObject current) where T : DependencyObject
        {
            if (current == null)
            {
                return null;
            }

            for (var index = 0; index < VisualTreeHelper.GetChildrenCount(current); index++)
            {
                var child = VisualTreeHelper.GetChild(current, index);
                if (child is T target)
                {
                    return target;
                }

                var nestedTarget = FindDescendant<T>(child);
                if (nestedTarget != null)
                {
                    return nestedTarget;
                }
            }

            return null;
        }
    }
}

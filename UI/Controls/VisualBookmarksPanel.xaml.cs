using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using XlHub.Models;
using XlHub.ViewModels;

namespace XlHub.UI.Controls
{
    public partial class VisualBookmarksPanel : UserControl
    {
        private Point _dragStartPoint;
        private VisualBookmarkItem _draggedBookmark;

        public VisualBookmarksPanel()
        {
            InitializeComponent();
        }

        private void BookmarksListBox_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (!(DataContext is VisualBookmarksViewModel viewModel))
            {
                return;
            }

            var originalSource = e.OriginalSource as DependencyObject;

            // Only navigate when a real bookmark row was double-clicked, not the delete button or empty space.
            if (UiTreeHelper.FindAncestor<Button>(originalSource) != null)
            {
                return;
            }

            var listBoxItem = UiTreeHelper.FindAncestor<ListBoxItem>(originalSource);
            if (!(listBoxItem?.DataContext is VisualBookmarkItem bookmark))
            {
                return;
            }

            if (viewModel.GoToBookmarkCommand.CanExecute(bookmark))
            {
                viewModel.GoToBookmarkCommand.Execute(bookmark);
                e.Handled = true;
            }
        }

        private void BookmarksListBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter ||
                DataContext is not VisualBookmarksViewModel viewModel ||
                !viewModel.GoToBookmarkCommand.CanExecute(null))
            {
                return;
            }

            viewModel.GoToBookmarkCommand.Execute(null);
            e.Handled = true;
        }

        private void BookmarksListBox_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var originalSource = e.OriginalSource as DependencyObject;

            // Pressing the delete button (or any button) should not start a drag.
            if (UiTreeHelper.FindAncestor<Button>(originalSource) != null)
            {
                _draggedBookmark = null;
                return;
            }

            var listBoxItem = UiTreeHelper.FindAncestor<ListBoxItem>(originalSource);
            _draggedBookmark = listBoxItem?.DataContext as VisualBookmarkItem;
            _dragStartPoint = e.GetPosition(BookmarksListBox);

            // Do not handle the event so selection and double-click still work.
        }

        private void BookmarksListBox_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            if (e.LeftButton != MouseButtonState.Pressed ||
                _draggedBookmark == null ||
                !(DataContext is VisualBookmarksViewModel viewModel))
            {
                return;
            }

            // Reorder is unavailable while the list is filtered to the current workbook.
            if (viewModel.ShowCurrentWorkbookOnly)
            {
                return;
            }

            var currentPoint = e.GetPosition(BookmarksListBox);
            var delta = currentPoint - _dragStartPoint;
            if (Math.Abs(delta.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(delta.Y) < SystemParameters.MinimumVerticalDragDistance)
            {
                return;
            }

            var dragged = _draggedBookmark;
            _draggedBookmark = null;
            viewModel.BeginBookmarkDrag(dragged);
            DragDrop.DoDragDrop(BookmarksListBox, dragged, DragDropEffects.Move);
            viewModel.ClearBookmarkDragState();
        }

        private void BookmarksListBox_DragOver(object sender, DragEventArgs e)
        {
            if (!(DataContext is VisualBookmarksViewModel viewModel) ||
                !e.Data.GetDataPresent(typeof(VisualBookmarkItem)))
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var targetItem = UiTreeHelper.FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetBookmark = targetItem?.DataContext as VisualBookmarkItem;
            var sourceBookmark = e.Data.GetData(typeof(VisualBookmarkItem)) as VisualBookmarkItem;
            if (!viewModel.CanMoveBookmark(sourceBookmark, targetBookmark))
            {
                viewModel.UpdateBookmarkDropTarget(null, false);
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var insertAfterTarget = targetItem != null &&
                                    e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2;
            viewModel.UpdateBookmarkDropTarget(targetBookmark, insertAfterTarget);

            e.Effects = DragDropEffects.Move;
            e.Handled = true;
        }

        private void BookmarksListBox_DragLeave(object sender, DragEventArgs e)
        {
            if (DataContext is VisualBookmarksViewModel viewModel &&
                !BookmarksListBox.IsMouseOver)
            {
                viewModel.UpdateBookmarkDropTarget(null, false);
            }
        }

        private void BookmarksListBox_Drop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(typeof(VisualBookmarkItem)) ||
                !(DataContext is VisualBookmarksViewModel viewModel))
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var sourceBookmark = (VisualBookmarkItem)e.Data.GetData(typeof(VisualBookmarkItem));
            var targetItem = UiTreeHelper.FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject);
            var targetBookmark = targetItem?.DataContext as VisualBookmarkItem;
            var insertAfterTarget = targetItem != null &&
                                    e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2;

            if (sourceBookmark == null ||
                targetBookmark == null ||
                !viewModel.CanMoveBookmark(sourceBookmark, targetBookmark))
            {
                e.Effects = DragDropEffects.None;
            }
            else
            {
                viewModel.MoveBookmark(sourceBookmark, targetBookmark, insertAfterTarget);
            }

            viewModel.ClearBookmarkDragState();
            e.Handled = true;
        }
    }
}

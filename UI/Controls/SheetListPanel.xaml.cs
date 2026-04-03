using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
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
            if (e.LeftButton != MouseButtonState.Pressed || _draggedSheet == null)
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
            DragDrop.DoDragDrop(SheetListBox, _draggedSheet, DragDropEffects.Move);
            _dragInProgress = false;
            _draggedSheet = null;
        }

        private void SheetListBox_DragOver(object sender, DragEventArgs e)
        {
            e.Effects = e.Data.GetDataPresent(typeof(SheetItem))
                ? DragDropEffects.Move
                : DragDropEffects.None;
            e.Handled = true;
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

            if (sourceSheet == null || targetSheet == null || sourceSheet.Index == targetSheet.Index)
            {
                return;
            }

            viewModel.MoveSheet(sourceSheet.Index, targetSheet.Index);
            e.Handled = true;
        }

        private void SheetListBox_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (_dragInProgress || !(DataContext is NavigatorViewModel viewModel))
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

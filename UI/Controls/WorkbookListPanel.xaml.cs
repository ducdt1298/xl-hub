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
        public WorkbookListPanel()
        {
            InitializeComponent();
        }

        private void WorkbookListBox_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (!(DataContext is NavigatorViewModel viewModel))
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

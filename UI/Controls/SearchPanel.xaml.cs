using System;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using XlPilot.ViewModels;

namespace XlPilot.UI.Controls
{
    public partial class SearchPanel : UserControl
    {
        private const double DefaultSheetColumnWidth = 110;

        private INotifyPropertyChanged _viewModelNotifier;
        private SearchViewModel _searchViewModel;
        private double _sheetColumnVisibleWidth = DefaultSheetColumnWidth;

        public SearchPanel()
        {
            InitializeComponent();
            DataContextChanged += SearchPanel_DataContextChanged;
            ResultListView.AddHandler(
                ListViewItem.PreviewMouseLeftButtonDownEvent,
                new MouseButtonEventHandler(ResultListViewItem_PreviewMouseLeftButtonDown),
                true);
            ResultListView.AddHandler(
                ListViewItem.PreviewKeyDownEvent,
                new KeyEventHandler(ResultListViewItem_PreviewKeyDown),
                true);
        }

        private void SearchTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (DataContext is not SearchViewModel searchViewModel)
            {
                return;
            }

            if (e.Key == Key.Enter)
            {
                searchViewModel.AdvanceResultSelection();
                e.Handled = true;
            }
            else if (e.Key == Key.Down)
            {
                searchViewModel.MoveResultSelection(1);
                e.Handled = true;
            }
            else if (e.Key == Key.Up)
            {
                searchViewModel.MoveResultSelection(-1);
                e.Handled = true;
            }
        }

        private void ResultListView_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (DataContext is SearchViewModel searchViewModel)
            {
                searchViewModel.ActivateSelectedResult();
            }

            if (ResultListView.SelectedItem != null)
            {
                ResultListView.ScrollIntoView(ResultListView.SelectedItem);
            }

            FocusSelectedResultRow();
        }

        private void ResultListView_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter && DataContext is SearchViewModel searchViewModel)
            {
                searchViewModel.AdvanceResultSelection();
                e.Handled = true;
            }
        }

        private void ScopeMenuButton_Click(object sender, RoutedEventArgs e)
        {
            if (ScopeMenuButton.ContextMenu == null)
            {
                return;
            }

            ScopeMenuButton.ContextMenu.PlacementTarget = ScopeMenuButton;
            ScopeMenuButton.ContextMenu.IsOpen = true;
        }

        private void ResultListViewItem_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (FindAncestor<SearchHighlightTextBlock>(e.OriginalSource as DependencyObject) is
                { IsValueTextSelectable: true })
            {
                return;
            }

            var item = FindAncestor<ListViewItem>(e.OriginalSource as DependencyObject);
            if (item == null)
            {
                return;
            }

            item.IsSelected = true;
            item.Focus();
        }

        private void ResultListViewItem_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (DataContext is not SearchViewModel searchViewModel ||
                FindAncestor<SearchHighlightTextBlock>(Keyboard.FocusedElement as DependencyObject) is
                { IsValueTextSelectable: true })
            {
                return;
            }

            if (e.Key == Key.Down)
            {
                searchViewModel.MoveResultSelection(1);
                FocusSelectedResultRow();
                e.Handled = true;
            }
            else if (e.Key == Key.Up)
            {
                searchViewModel.MoveResultSelection(-1);
                FocusSelectedResultRow();
                e.Handled = true;
            }
        }

        private void SearchPanel_DataContextChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            if (_viewModelNotifier != null)
            {
                _viewModelNotifier.PropertyChanged -= SearchViewModel_PropertyChanged;
            }

            if (_searchViewModel != null)
            {
                _searchViewModel.ResultSelectionAdvanced -= SearchViewModel_ResultSelectionAdvanced;
            }

            _viewModelNotifier = e.NewValue as INotifyPropertyChanged;
            if (_viewModelNotifier != null)
            {
                _viewModelNotifier.PropertyChanged += SearchViewModel_PropertyChanged;
            }

            _searchViewModel = e.NewValue as SearchViewModel;
            if (_searchViewModel != null)
            {
                _searchViewModel.ResultSelectionAdvanced += SearchViewModel_ResultSelectionAdvanced;
            }

            SyncSheetColumnWidth();
        }

        private void SearchViewModel_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(SearchViewModel.IsWorkbookScope))
            {
                Dispatcher.BeginInvoke((Action)SyncSheetColumnWidth, DispatcherPriority.Background);
            }
        }

        private void SyncSheetColumnWidth()
        {
            if (ResultSheetColumn == null)
            {
                return;
            }

            if (DataContext is SearchViewModel searchViewModel && searchViewModel.IsWorkbookScope)
            {
                ResultSheetColumn.Width = _sheetColumnVisibleWidth > 0
                    ? _sheetColumnVisibleWidth
                    : DefaultSheetColumnWidth;
                return;
            }

            if (ResultSheetColumn.Width > 0)
            {
                _sheetColumnVisibleWidth = ResultSheetColumn.Width;
            }

            ResultSheetColumn.Width = 0;
        }

        private void SearchViewModel_ResultSelectionAdvanced(object sender, EventArgs e)
        {
            RestoreSearchTextBoxFocus();
        }

        private void RestoreSearchTextBoxFocus()
        {
            Dispatcher.BeginInvoke(
                new Action(() =>
                {
                    SearchTextBox.Focus();
                    Keyboard.Focus(SearchTextBox);
                    SearchTextBox.CaretIndex = SearchTextBox.Text?.Length ?? 0;
                }),
                DispatcherPriority.ApplicationIdle);
        }

        private void FocusSelectedResultRow()
        {
            if (ResultListView.SelectedItem == null)
            {
                return;
            }

            Dispatcher.BeginInvoke(
                new Action(() =>
                {
                    ResultListView.ScrollIntoView(ResultListView.SelectedItem);
                    if (ResultListView.ItemContainerGenerator.ContainerFromItem(ResultListView.SelectedItem)
                        is ListViewItem item)
                    {
                        item.Focus();
                        Keyboard.Focus(item);
                    }
                }),
                DispatcherPriority.Background);
        }

        private static T FindAncestor<T>(DependencyObject current)
            where T : DependencyObject
        {
            while (current != null)
            {
                if (current is T match)
                {
                    return match;
                }

                current = GetParentObject(current);
            }

            return null;
        }

        private static DependencyObject GetParentObject(DependencyObject current)
        {
            if (current == null)
            {
                return null;
            }

            if (current is FrameworkContentElement contentElement)
            {
                return contentElement.Parent;
            }

            try
            {
                return VisualTreeHelper.GetParent(current) ?? LogicalTreeHelper.GetParent(current);
            }
            catch (InvalidOperationException)
            {
                return LogicalTreeHelper.GetParent(current);
            }
        }
    }
}

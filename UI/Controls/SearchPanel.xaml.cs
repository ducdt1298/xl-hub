using System;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using XlSpeedUp.ViewModels;

namespace XlSpeedUp.UI.Controls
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
        }

        private void SearchTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter && DataContext is SearchViewModel searchViewModel)
            {
                searchViewModel.AdvanceResultSelection();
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
        }

        private void ResultListView_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter && DataContext is SearchViewModel searchViewModel)
            {
                searchViewModel.AdvanceResultSelection();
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
    }
}

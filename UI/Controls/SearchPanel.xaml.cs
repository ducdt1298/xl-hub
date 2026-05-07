using System;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using XlHub.Models;
using XlHub.Services;
using XlHub.ViewModels;

namespace XlHub.UI.Controls
{
    public partial class SearchPanel : UserControl
    {
        private const double DefaultSheetColumnWidth = 110;

        private enum ResultSelectionChangeSource
        {
            None,
            Mouse,
            KeyboardNavigation,
            Programmatic
        }

        private INotifyPropertyChanged _viewModelNotifier;
        private SearchViewModel _searchViewModel;
        private double _sheetColumnVisibleWidth = DefaultSheetColumnWidth;
        private int _focusRestoreVersion;
        private bool _isKeyboardFocusRestorePending;
        private ResultSelectionChangeSource _selectionChangeSource;
        private int _nextResultActivationId;
        private int _pendingResultFocusActivationId;
        private int _resultFocusRestoreVersion;
        private bool _hasPendingResultFocusRestore;
        private bool _isPendingResultFocusActivationCompleted;
        private bool _isAwaitingMouseReleaseForResultFocusRestore;
        private bool _suppressResultSelectionActivation;
        private SearchActivationSource _pendingResultFocusSource = SearchActivationSource.Programmatic;

        public SearchPanel()
        {
            InitializeComponent();
            DataContextChanged += SearchPanel_DataContextChanged;
            IsVisibleChanged += SearchPanel_IsVisibleChanged;
            PreviewMouseLeftButtonDown += SearchPanel_PreviewMouseLeftButtonDown;
            AddHandler(
                PreviewMouseLeftButtonUpEvent,
                new MouseButtonEventHandler(SearchPanel_PreviewMouseLeftButtonUp),
                true);
            ResultListView.AddHandler(
                ListViewItem.PreviewMouseLeftButtonDownEvent,
                new MouseButtonEventHandler(ResultListViewItem_PreviewMouseLeftButtonDown),
                true);
            ResultListView.AddHandler(
                ListViewItem.PreviewKeyDownEvent,
                new KeyEventHandler(ResultListViewItem_PreviewKeyDown),
                true);
        }

        internal void FocusSearchInput()
        {
            Dispatcher.BeginInvoke(
                new Action(() =>
                {
                    if (SearchTextBox == null || !IsLoaded || !IsVisible)
                    {
                        return;
                    }

                    CancelPendingSearchTextFocusRestore();
                    CancelPendingResultFocusRestore();
                    SearchTextBox.Focus();
                    Keyboard.Focus(SearchTextBox);
                    SearchTextBox.CaretIndex = SearchTextBox.Text?.Length ?? 0;
                }),
                DispatcherPriority.ApplicationIdle);
        }

        private void SearchTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (DataContext is not SearchViewModel searchViewModel)
            {
                return;
            }

            if (e.Key == Key.Enter)
            {
                _selectionChangeSource = ResultSelectionChangeSource.Programmatic;
                CancelPendingResultFocusRestore();
                RequestSearchTextFocusRestore();
                searchViewModel.AdvanceResultSelection();
                e.Handled = true;
            }
            else if (e.Key == Key.Down)
            {
                _selectionChangeSource = ResultSelectionChangeSource.Programmatic;
                CancelPendingResultFocusRestore();
                searchViewModel.MoveResultSelection(1);
                e.Handled = true;
            }
            else if (e.Key == Key.Up)
            {
                _selectionChangeSource = ResultSelectionChangeSource.Programmatic;
                CancelPendingResultFocusRestore();
                searchViewModel.MoveResultSelection(-1);
                e.Handled = true;
            }
        }

        private void ResultListView_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var selectionSource = _selectionChangeSource;
            _selectionChangeSource = ResultSelectionChangeSource.None;
            var suppressActivation = _suppressResultSelectionActivation;

            if (ResultListView.SelectedItem == null)
            {
                CancelPendingResultFocusRestore();
                return;
            }

            if (selectionSource == ResultSelectionChangeSource.Programmatic ||
                selectionSource == ResultSelectionChangeSource.None)
            {
                CancelPendingResultFocusRestore();
            }

            if (DataContext is SearchViewModel searchViewModel)
            {
                if (suppressActivation)
                {
                    EnsureSelectedResultVisible();
                    return;
                }

                if (selectionSource == ResultSelectionChangeSource.KeyboardNavigation)
                {
                    searchViewModel.ActivateSelectedResult(
                        BeginResultFocusRestore(SearchActivationSource.KeyboardNavigation),
                        HandleSearchActivationCompleted);
                }
                else if (selectionSource == ResultSelectionChangeSource.Mouse)
                {
                    searchViewModel.ActivateSelectedResult(
                        BeginResultFocusRestore(SearchActivationSource.Mouse),
                        HandleSearchActivationCompleted);
                }
                else
                {
                    searchViewModel.ActivateSelectedResult(
                        new SearchActivationRequest(0, SearchActivationSource.Programmatic));
                }
            }

            EnsureSelectedResultVisible();
        }

        private void ResultListView_KeyDown(object sender, KeyEventArgs e)
        {
            if (DataContext is not SearchViewModel searchViewModel)
            {
                return;
            }

            if (e.Key == Key.Enter)
            {
                _selectionChangeSource = ResultSelectionChangeSource.Programmatic;
                CancelPendingResultFocusRestore();
                RequestSearchTextFocusRestore();
                searchViewModel.AdvanceResultSelection();
                e.Handled = true;
            }
            else if (e.Key == Key.Down)
            {
                ActivateKeyboardResultNavigation(searchViewModel, 1);
                e.Handled = true;
            }
            else if (e.Key == Key.Up)
            {
                ActivateKeyboardResultNavigation(searchViewModel, -1);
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
            CancelPendingSearchTextFocusRestore();
            CancelPendingResultFocusRestore();

            var item = FindAncestor<ListViewItem>(e.OriginalSource as DependencyObject);
            if (item?.DataContext is not SearchResultItem clickedResult ||
                DataContext is not SearchViewModel searchViewModel)
            {
                return;
            }

            _selectionChangeSource = ResultSelectionChangeSource.Mouse;
            _suppressResultSelectionActivation = true;
            try
            {
                searchViewModel.SelectedResult = clickedResult;
                item.IsSelected = true;
            }
            finally
            {
                _suppressResultSelectionActivation = false;
                _selectionChangeSource = ResultSelectionChangeSource.None;
            }

            item.Focus();
            Keyboard.Focus(item);

            searchViewModel.ActivateSelectedResult(
                BeginResultFocusRestore(SearchActivationSource.Mouse),
                HandleSearchActivationCompleted);

            e.Handled = true;
        }

        private void ResultListViewItem_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (DataContext is not SearchViewModel searchViewModel)
            {
                return;
            }

            if (e.Key == Key.Down)
            {
                ActivateKeyboardResultNavigation(searchViewModel, 1);
                e.Handled = true;
            }
            else if (e.Key == Key.Up)
            {
                ActivateKeyboardResultNavigation(searchViewModel, -1);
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
            if (!_isKeyboardFocusRestorePending)
            {
                return;
            }

            RestoreSearchTextBoxFocus(_focusRestoreVersion);
        }

        private void SearchPanel_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            CancelPendingSearchTextFocusRestore();
            CancelPendingResultFocusRestore();
        }

        private void SearchPanel_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (!_isAwaitingMouseReleaseForResultFocusRestore ||
                !_isPendingResultFocusActivationCompleted)
            {
                return;
            }

            SchedulePendingResultFocusRestore(
                _pendingResultFocusActivationId,
                _resultFocusRestoreVersion);
        }

        private void SearchPanel_IsVisibleChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            if (IsVisible)
            {
                return;
            }

            CancelPendingSearchTextFocusRestore();
            CancelPendingResultFocusRestore();
        }

        private void RequestSearchTextFocusRestore()
        {
            _isKeyboardFocusRestorePending = true;
            _focusRestoreVersion++;
        }

        private void CancelPendingSearchTextFocusRestore()
        {
            _focusRestoreVersion++;
            _isKeyboardFocusRestorePending = false;
        }

        private void CancelPendingResultFocusRestore()
        {
            _resultFocusRestoreVersion++;
            _pendingResultFocusActivationId = 0;
            _hasPendingResultFocusRestore = false;
            _isPendingResultFocusActivationCompleted = false;
            _isAwaitingMouseReleaseForResultFocusRestore = false;
            _pendingResultFocusSource = SearchActivationSource.Programmatic;
        }

        private void RestoreSearchTextBoxFocus(int scheduledVersion)
        {
            Dispatcher.BeginInvoke(
                new Action(() =>
                {
                    if (!_isKeyboardFocusRestorePending ||
                        scheduledVersion != _focusRestoreVersion ||
                        SearchTextBox == null ||
                        !IsLoaded ||
                        !IsVisible ||
                        Mouse.LeftButton == MouseButtonState.Pressed)
                    {
                        return;
                    }

                    _isKeyboardFocusRestorePending = false;
                    SearchTextBox.Focus();
                    Keyboard.Focus(SearchTextBox);
                    SearchTextBox.CaretIndex = SearchTextBox.Text?.Length ?? 0;
                }),
                DispatcherPriority.ApplicationIdle);
        }

        private void ActivateKeyboardResultNavigation(SearchViewModel searchViewModel, int offset)
        {
            if (searchViewModel == null || offset == 0)
            {
                return;
            }

            var previousResult = searchViewModel.SelectedResult;
            BeginKeyboardResultNavigation();

            searchViewModel.MoveResultSelection(offset);
            EnsureSelectedResultVisible();

            if (!ReferenceEquals(previousResult, searchViewModel.SelectedResult) ||
                searchViewModel.SelectedResult == null)
            {
                return;
            }

            searchViewModel.ActivateSelectedResult(
                BeginResultFocusRestore(SearchActivationSource.KeyboardNavigation),
                HandleSearchActivationCompleted);
        }

        private void BeginKeyboardResultNavigation()
        {
            CancelPendingSearchTextFocusRestore();

            _selectionChangeSource = ResultSelectionChangeSource.KeyboardNavigation;
        }

        private SearchActivationRequest BeginResultFocusRestore(SearchActivationSource source)
        {
            CancelPendingResultFocusRestore();
            _pendingResultFocusActivationId = ++_nextResultActivationId;
            _hasPendingResultFocusRestore = true;
            _isPendingResultFocusActivationCompleted = false;
            _isAwaitingMouseReleaseForResultFocusRestore = false;
            _pendingResultFocusSource = source;

            return new SearchActivationRequest(_pendingResultFocusActivationId, source);
        }

        private void HandleSearchActivationCompleted(SearchActivationCompletion completion)
        {
            Dispatcher.BeginInvoke(
                new Action(() => ApplySearchActivationCompletion(completion)),
                DispatcherPriority.Background);
        }

        private void ApplySearchActivationCompletion(SearchActivationCompletion completion)
        {
            if (completion == null ||
                !_hasPendingResultFocusRestore ||
                completion.Source != _pendingResultFocusSource ||
                completion.ActivationId != _pendingResultFocusActivationId ||
                completion.Status == SearchActivationStatus.Skipped)
            {
                return;
            }

            _isPendingResultFocusActivationCompleted = true;
            _isAwaitingMouseReleaseForResultFocusRestore = false;
            SchedulePendingResultFocusRestore(
                completion.ActivationId,
                _resultFocusRestoreVersion);
        }

        private void EnsureSelectedResultVisible()
        {
            if (ResultListView.SelectedItem == null)
            {
                return;
            }

            ResultListView.ScrollIntoView(ResultListView.SelectedItem);
        }

        private void SchedulePendingResultFocusRestore(int activationId, int scheduledVersion)
        {
            Dispatcher.BeginInvoke(
                new Action(() => TryRestorePendingResultFocus(activationId, scheduledVersion)),
                DispatcherPriority.ApplicationIdle);
        }

        private void TryRestorePendingResultFocus(int activationId, int scheduledVersion)
        {
            if (!CanRestoreResultFocusNow(activationId, scheduledVersion))
            {
                return;
            }

            RestoreKeyboardFocusToSelectedResultIfNeeded();
        }

        private bool CanRestoreResultFocusNow(int activationId, int scheduledVersion)
        {
            if (!_hasPendingResultFocusRestore ||
                !_isPendingResultFocusActivationCompleted ||
                activationId != _pendingResultFocusActivationId ||
                scheduledVersion != _resultFocusRestoreVersion ||
                ResultListView.SelectedItem == null ||
                !IsLoaded ||
                !IsVisible)
            {
                return false;
            }

            if (Mouse.LeftButton == MouseButtonState.Pressed)
            {
                _isAwaitingMouseReleaseForResultFocusRestore = true;
                return false;
            }

            _isAwaitingMouseReleaseForResultFocusRestore = false;
            return true;
        }

        private void RestoreKeyboardFocusToSelectedResultIfNeeded()
        {
            _hasPendingResultFocusRestore = false;
            _isPendingResultFocusActivationCompleted = false;
            _isAwaitingMouseReleaseForResultFocusRestore = false;
            _pendingResultFocusActivationId = 0;
            _pendingResultFocusSource = SearchActivationSource.Programmatic;

            EnsureSelectedResultVisible();
            ResultListView.Focus();
            Keyboard.Focus(ResultListView);

            if (ResultListView.ItemContainerGenerator.ContainerFromItem(ResultListView.SelectedItem)
                is ListViewItem item)
            {
                item.Focus();
                Keyboard.Focus(item);
            }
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

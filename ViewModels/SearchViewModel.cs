using System;
using System.Windows.Threading;
using XlPilot.Models;
using XlPilot.Services;

namespace XlPilot.ViewModels
{
    internal sealed class SearchViewModel : BaseViewModel, IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly Dispatcher _dispatcher;
        private readonly DispatcherTimer _searchDebounceTimer;

        private string _searchText;
        private string _replaceText;
        private bool _isReplaceVisible;
        private bool _isMatchCase;
        private SearchScope _scope = SearchScope.Sheet;
        private SearchResultItem _selectedResult;
        private string _searchStatusText = string.Empty;
        private int _completedResultCount;
        private bool _isSearchInProgress;
        private bool _isReplaceAllInProgress;
        private string _appliedSearchText = string.Empty;
        private bool _appliedIsMatchCase;
        private SearchScope _appliedScope = SearchScope.Sheet;
        private string _appliedWorkbookName;
        private string _appliedSheetName;
        private bool _selectFirstResultWhenApplied;
        private int _activeSearchRequestId;
        private bool _disposed;

        public event EventHandler ResultSelectionAdvanced;

        public SearchViewModel(ExcelInteropService excelService)
        {
            _excelService = excelService;
            _dispatcher = Dispatcher.CurrentDispatcher;
            Results = new RangeObservableCollection<SearchResultItem>();

            ToggleReplaceCommand = new RelayCommand(_ => IsReplaceVisible = !IsReplaceVisible);
            ReplaceSelectedCommand = new RelayCommand(
                _ => ReplaceSelectedResult(),
                _ => SelectedResult != null &&
                    !string.IsNullOrWhiteSpace(SearchText) &&
                    !IsSearchInProgress &&
                    !IsReplaceAllInProgress);
            ReplaceAllCommand = new RelayCommand(
                _ => ReplaceAllResults(),
                _ => Results.Count > 0 &&
                    !string.IsNullOrWhiteSpace(SearchText) &&
                    !IsSearchInProgress &&
                    !IsReplaceAllInProgress);
            CancelSearchCommand = new RelayCommand(
                _ => CancelActiveSearch(),
                _ => CanCancelSearch);
            SelectSheetScopeCommand = new RelayCommand(_ => IsSheetScope = true);
            SelectWorkbookScopeCommand = new RelayCommand(_ => IsWorkbookScope = true);

            _searchDebounceTimer = new DispatcherTimer(
                TimeSpan.FromMilliseconds(200),
                DispatcherPriority.Background,
                OnSearchDebounceTick,
                _dispatcher);
            _searchDebounceTimer.Stop();

            _excelService.WorkbookCatalogChanged += OnWorkbookCatalogChanged;
            _excelService.SheetCatalogChanged += OnSheetCatalogChanged;
        }

        public RangeObservableCollection<SearchResultItem> Results { get; }

        public RelayCommand ToggleReplaceCommand { get; }

        public RelayCommand ReplaceSelectedCommand { get; }

        public RelayCommand ReplaceAllCommand { get; }

        public RelayCommand CancelSearchCommand { get; }

        public RelayCommand SelectSheetScopeCommand { get; }

        public RelayCommand SelectWorkbookScopeCommand { get; }

        public string SearchText
        {
            get => _searchText;
            set
            {
                if (SetProperty(ref _searchText, value))
                {
                    QueueSearch();
                }
            }
        }

        public string ReplaceText
        {
            get => _replaceText;
            set => SetProperty(ref _replaceText, value);
        }

        public bool IsReplaceVisible
        {
            get => _isReplaceVisible;
            set => SetProperty(ref _isReplaceVisible, value);
        }

        public bool IsMatchCase
        {
            get => _isMatchCase;
            set
            {
                if (SetProperty(ref _isMatchCase, value))
                {
                    QueueSearch();
                }
            }
        }

        public bool IsSheetScope
        {
            get => _scope == SearchScope.Sheet;
            set
            {
                if (value && _scope != SearchScope.Sheet)
                {
                    _scope = SearchScope.Sheet;
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(IsWorkbookScope));
                    OnPropertyChanged(nameof(ScopeLabel));
                    QueueSearch();
                }
            }
        }

        public bool IsWorkbookScope
        {
            get => _scope == SearchScope.Workbook;
            set
            {
                if (value && _scope != SearchScope.Workbook)
                {
                    _scope = SearchScope.Workbook;
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(IsSheetScope));
                    OnPropertyChanged(nameof(ScopeLabel));
                    QueueSearch();
                }
            }
        }

        public string ScopeLabel => _scope == SearchScope.Workbook ? "Workbook" : "Sheet";

        public bool IsSearchInProgress
        {
            get => _isSearchInProgress;
            private set
            {
                if (SetProperty(ref _isSearchInProgress, value))
                {
                    OnPropertyChanged(nameof(CanCancelSearch));
                    RaiseCommandStates();
                }
            }
        }

        public bool IsReplaceAllInProgress
        {
            get => _isReplaceAllInProgress;
            private set
            {
                if (SetProperty(ref _isReplaceAllInProgress, value))
                {
                    OnPropertyChanged(nameof(CanCancelSearch));
                    OnPropertyChanged(nameof(CanEditSearchInputs));
                    RaiseCommandStates();
                }
            }
        }

        public bool CanCancelSearch =>
            IsSearchInProgress &&
            !IsReplaceAllInProgress &&
            _activeSearchRequestId > 0;

        public bool CanEditSearchInputs => !IsReplaceAllInProgress;

        public string SearchStatusText
        {
            get => _searchStatusText;
            private set
            {
                if (SetProperty(ref _searchStatusText, value ?? string.Empty))
                {
                    OnPropertyChanged(nameof(ResultSummaryText));
                }
            }
        }

        public string ResultSummaryText => SearchStatusText;

        public int CompletedResultCount
        {
            get => _completedResultCount;
            private set => SetProperty(ref _completedResultCount, value);
        }

        public SearchResultItem SelectedResult
        {
            get => _selectedResult;
            set
            {
                if (ReferenceEquals(_selectedResult, value))
                {
                    return;
                }

                if (_selectedResult != null)
                {
                    _selectedResult.IsSelected = false;
                    _selectedResult.IsValueTextSelectable = false;
                }

                _selectedResult = value;
                if (_selectedResult != null)
                {
                    _selectedResult.IsSelected = true;
                }

                OnPropertyChanged();
                RaiseCommandStates();
            }
        }

        public void ActivateSelectedResult(
            SearchActivationRequest request = null,
            Action<SearchActivationCompletion> onCompleted = null)
        {
            if (SelectedResult == null || _disposed)
            {
                onCompleted?.Invoke(
                    new SearchActivationCompletion(
                        request?.ActivationId ?? 0,
                        request?.Source ?? SearchActivationSource.Programmatic,
                        SearchActivationStatus.Failed,
                        new InvalidOperationException("Search result is no longer selected.")));
                return;
            }

            _excelService.ActivateSearchResult(SelectedResult, request, onCompleted);
        }

        public void AdvanceResultSelection()
        {
            if (_disposed)
            {
                return;
            }

            if (Results.Count > 0 && AreResultsCurrentForInputs())
            {
                SelectNextResult();
                return;
            }

            _selectFirstResultWhenApplied = true;

            if (IsSearchInProgress && AreResultsCurrentForInputs())
            {
                return;
            }

            _searchDebounceTimer.Stop();
            ExecuteSearch();
        }

        public void MoveResultSelection(int offset)
        {
            if (_disposed || Results.Count == 0 || offset == 0)
            {
                return;
            }

            var currentIndex = SelectedResult == null ? -1 : Results.IndexOf(SelectedResult);
            var nextIndex = currentIndex + offset;

            if (SelectedResult == null)
            {
                nextIndex = offset > 0 ? 0 : Results.Count - 1;
            }
            else if (nextIndex < 0)
            {
                nextIndex = Results.Count - 1;
            }
            else if (nextIndex >= Results.Count)
            {
                nextIndex = 0;
            }

            var nextResult = Results[nextIndex];
            var shouldActivateDirectly = ReferenceEquals(SelectedResult, nextResult);

            SelectedResult = nextResult;
            if (shouldActivateDirectly)
            {
                ActivateSelectedResult();
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _searchDebounceTimer.Stop();
            _searchDebounceTimer.Tick -= OnSearchDebounceTick;
            _excelService.WorkbookCatalogChanged -= OnWorkbookCatalogChanged;
            _excelService.SheetCatalogChanged -= OnSheetCatalogChanged;
            CancelActiveSearch();
            SelectedResult = null;
        }

        private void OnSearchDebounceTick(object sender, EventArgs e)
        {
            _searchDebounceTimer.Stop();
            ExecuteSearch();
        }

        private void QueueSearch()
        {
            if (_disposed || IsReplaceAllInProgress)
            {
                return;
            }

            CancelActiveSearch();
            _searchDebounceTimer.Stop();
            _searchDebounceTimer.Start();
        }

        private void ExecuteSearch()
        {
            if (_disposed || IsReplaceAllInProgress)
            {
                return;
            }

            _searchDebounceTimer.Stop();

            var options = BuildSearchOptions();
            if (string.IsNullOrWhiteSpace(options.Query))
            {
                CancelActiveSearch();
                ApplyEmptySearchState(options);
                return;
            }

            BeginSearchExecution(options);
            _activeSearchRequestId = _excelService.SearchCells(options, HandleSearchUpdate);
            if (_activeSearchRequestId <= 0)
            {
                IsSearchInProgress = false;
                SearchStatusText = "Search service is no longer available.";
            }

            OnPropertyChanged(nameof(CanCancelSearch));
            RaiseCommandStates();
        }

        private void HandleSearchUpdate(SearchExecutionUpdate update)
        {
            RunOnDispatcher(() => ApplySearchUpdate(update));
        }

        private void ApplySearchUpdate(SearchExecutionUpdate update)
        {
            if (_disposed || update == null || update.RequestId != _activeSearchRequestId)
            {
                return;
            }

            switch (update.Phase)
            {
                case SearchExecutionPhase.Started:
                    IsSearchInProgress = true;
                    SearchStatusText = update.StatusText;
                    CompletedResultCount = 0;
                    break;

                case SearchExecutionPhase.Batch:
                    if (update.ResultsBatch.Count > 0)
                    {
                        Results.AddRange(update.ResultsBatch);
                    }

                    CompletedResultCount = update.TotalResults;
                    SearchStatusText = update.StatusText;

                    if (_selectFirstResultWhenApplied && Results.Count > 0)
                    {
                        _selectFirstResultWhenApplied = false;
                        SelectedResult = Results[0];
                        ResultSelectionAdvanced?.Invoke(this, EventArgs.Empty);
                    }
                    break;

                case SearchExecutionPhase.Completed:
                case SearchExecutionPhase.Canceled:
                case SearchExecutionPhase.Failed:
                    _activeSearchRequestId = 0;
                    _selectFirstResultWhenApplied = false;
                    IsSearchInProgress = false;
                    CompletedResultCount = update.TotalResults;
                    SearchStatusText = update.StatusText;
                    RaiseCommandStates();
                    break;
            }
        }

        private void BeginSearchExecution(SearchMatchOptions options)
        {
            SelectedResult = null;
            Results.Clear();
            CompletedResultCount = 0;
            SearchStatusText = "Searching...";
            CaptureAppliedInputs(options);
            IsSearchInProgress = true;
            RaiseCommandStates();
        }

        private void ApplyEmptySearchState(SearchMatchOptions options)
        {
            _activeSearchRequestId = 0;
            _selectFirstResultWhenApplied = false;
            SelectedResult = null;
            Results.Clear();
            CompletedResultCount = 0;
            SearchStatusText = string.Empty;
            CaptureAppliedInputs(options);
            IsSearchInProgress = false;
            RaiseCommandStates();
        }

        private void ReplaceSelectedResult()
        {
            if (SelectedResult == null ||
                string.IsNullOrWhiteSpace(SearchText) ||
                IsSearchInProgress ||
                IsReplaceAllInProgress)
            {
                return;
            }

            _excelService.ReplaceMatch(SelectedResult, BuildSearchOptions(), ReplaceText ?? string.Empty);
            ExecuteSearch();
        }

        private void ReplaceAllResults()
        {
            if (Results.Count == 0 ||
                string.IsNullOrWhiteSpace(SearchText) ||
                IsSearchInProgress ||
                IsReplaceAllInProgress)
            {
                return;
            }

            _searchDebounceTimer.Stop();
            IsReplaceAllInProgress = true;
            SearchStatusText = "Replacing...";
            RaiseCommandStates();

            _excelService.ReplaceAllMatches(
                BuildSearchOptions(),
                ReplaceText ?? string.Empty,
                HandleReplaceAllUpdate);
        }

        private void HandleReplaceAllUpdate(ReplaceAllExecutionUpdate update)
        {
            RunOnDispatcher(() => ApplyReplaceAllUpdate(update));
        }

        private void ApplyReplaceAllUpdate(ReplaceAllExecutionUpdate update)
        {
            if (_disposed || update == null)
            {
                return;
            }

            SearchStatusText = update.StatusText;

            switch (update.Phase)
            {
                case ReplaceAllExecutionPhase.Started:
                case ReplaceAllExecutionPhase.Progress:
                    IsReplaceAllInProgress = true;
                    break;

                case ReplaceAllExecutionPhase.Completed:
                    IsReplaceAllInProgress = false;
                    RaiseCommandStates();
                    ExecuteSearch();
                    break;

                case ReplaceAllExecutionPhase.Failed:
                    IsReplaceAllInProgress = false;
                    RaiseCommandStates();
                    break;
            }
        }

        private void CancelActiveSearch()
        {
            if (_activeSearchRequestId <= 0)
            {
                return;
            }

            _excelService.CancelSearch(_activeSearchRequestId);
        }

        private SearchMatchOptions BuildSearchOptions()
        {
            return new SearchMatchOptions
            {
                Query = SearchText ?? string.Empty,
                IsMatchCase = IsMatchCase,
                IsAccentInsensitive = true,
                Scope = _scope
            };
        }

        private bool AreResultsCurrentForInputs()
        {
            return string.Equals(_appliedSearchText, SearchText ?? string.Empty, StringComparison.Ordinal) &&
                _appliedIsMatchCase == IsMatchCase &&
                _appliedScope == _scope;
        }

        private void CaptureAppliedInputs(SearchMatchOptions options)
        {
            _appliedSearchText = options?.Query ?? string.Empty;
            _appliedIsMatchCase = options?.IsMatchCase == true;
            _appliedScope = options?.Scope ?? SearchScope.Sheet;
            _appliedWorkbookName = _excelService.GetActiveWorkbookName();
            _appliedSheetName = _excelService.GetActiveSheetName();
        }

        private void SelectNextResult()
        {
            MoveResultSelection(1);
            ResultSelectionAdvanced?.Invoke(this, EventArgs.Empty);
        }

        private void OnWorkbookCatalogChanged(object sender, EventArgs e)
        {
            SyncSelectedResultWithActiveContext();

            if (_disposed ||
                _scope != SearchScope.Workbook ||
                string.IsNullOrWhiteSpace(SearchText) ||
                IsReplaceAllInProgress)
            {
                return;
            }

            var activeWorkbook = _excelService.GetActiveWorkbookName();
            if (string.Equals(_appliedWorkbookName, activeWorkbook, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            QueueSearch();
        }

        private void OnSheetCatalogChanged(object sender, EventArgs e)
        {
            SyncSelectedResultWithActiveContext();

            if (_disposed ||
                _scope != SearchScope.Sheet ||
                string.IsNullOrWhiteSpace(SearchText) ||
                IsReplaceAllInProgress)
            {
                return;
            }

            var activeWorkbook = _excelService.GetActiveWorkbookName();
            var activeSheet = _excelService.GetActiveSheetName();
            if (string.Equals(_appliedWorkbookName, activeWorkbook, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(_appliedSheetName, activeSheet, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            QueueSearch();
        }

        private void SyncSelectedResultWithActiveContext()
        {
            if (_disposed || SelectedResult == null)
            {
                return;
            }

            var activeWorkbook = _excelService.GetActiveWorkbookName();
            var activeSheet = _excelService.GetActiveSheetName();
            if (!string.Equals(SelectedResult.WorkbookName, activeWorkbook, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(SelectedResult.SheetName, activeSheet, StringComparison.OrdinalIgnoreCase))
            {
                RunOnDispatcher(() => SelectedResult = null);
            }
        }

        private void RaiseCommandStates()
        {
            CancelSearchCommand.RaiseCanExecuteChanged();
            ReplaceAllCommand.RaiseCanExecuteChanged();
            ReplaceSelectedCommand.RaiseCanExecuteChanged();
        }

        private void RunOnDispatcher(Action action)
        {
            if (_dispatcher.CheckAccess())
            {
                action();
                return;
            }

            _dispatcher.BeginInvoke(action);
        }
    }
}

using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows.Threading;
using XlSpeedUp.Models;
using XlSpeedUp.Services;

namespace XlSpeedUp.ViewModels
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
        private string _resultSummaryText = string.Empty;
        private string _appliedSearchText = string.Empty;
        private bool _appliedIsMatchCase;
        private SearchScope _appliedScope = SearchScope.Sheet;
        private string _appliedWorkbookName;
        private string _appliedSheetName;
        private bool _selectFirstResultWhenApplied;
        private int _searchRequestVersion;
        private bool _disposed;

        public event EventHandler ResultSelectionAdvanced;

        public SearchViewModel(ExcelInteropService excelService)
        {
            _excelService = excelService;
            _dispatcher = Dispatcher.CurrentDispatcher;
            Results = new ObservableCollection<SearchResultItem>();

            ToggleReplaceCommand = new RelayCommand(_ => IsReplaceVisible = !IsReplaceVisible);
            ReplaceSelectedCommand = new RelayCommand(
                _ => ReplaceSelectedResult(),
                _ => SelectedResult != null && !string.IsNullOrEmpty(SearchText));
            ReplaceAllCommand = new RelayCommand(
                _ => ReplaceAllResults(),
                _ => Results.Count > 0 && !string.IsNullOrEmpty(SearchText));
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

        public ObservableCollection<SearchResultItem> Results { get; }

        public RelayCommand ToggleReplaceCommand { get; }

        public RelayCommand ReplaceSelectedCommand { get; }

        public RelayCommand ReplaceAllCommand { get; }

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

        public string ResultSummaryText
        {
            get => _resultSummaryText;
            private set => SetProperty(ref _resultSummaryText, value ?? string.Empty);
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
                ReplaceSelectedCommand.RaiseCanExecuteChanged();
            }
        }

        public void ActivateSelectedResult()
        {
            if (SelectedResult == null)
            {
                return;
            }

            _excelService.ActivateSearchResult(SelectedResult);
        }

        public void AdvanceResultSelection()
        {
            if (_disposed)
            {
                return;
            }

            if (!AreResultsCurrentForInputs() || _searchDebounceTimer.IsEnabled)
            {
                _selectFirstResultWhenApplied = true;
                _searchDebounceTimer.Stop();
                ExecuteSearch();
                return;
            }

            SelectNextResult();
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
            SelectedResult = null;
        }

        private void OnSearchDebounceTick(object sender, EventArgs e)
        {
            _searchDebounceTimer.Stop();
            ExecuteSearch();
        }

        private void QueueSearch()
        {
            if (_disposed)
            {
                return;
            }

            _searchDebounceTimer.Stop();
            _searchDebounceTimer.Start();
        }

        private void ExecuteSearch()
        {
            if (_disposed)
            {
                return;
            }

            var requestVersion = ++_searchRequestVersion;
            var options = BuildSearchOptions();
            if (string.IsNullOrWhiteSpace(options.Query))
            {
                ApplyResults(Array.Empty<SearchResultItem>(), requestVersion, options);
                return;
            }

            _excelService.SearchCells(
                options,
                results => ApplyResults(results ?? Array.Empty<SearchResultItem>(), requestVersion, options));
        }

        private void ApplyResults(
            IReadOnlyList<SearchResultItem> results,
            int requestVersion,
            SearchMatchOptions appliedOptions)
        {
            RunOnDispatcher(() =>
            {
                if (_disposed || requestVersion != _searchRequestVersion)
                {
                    return;
                }

                SelectedResult = null;
                Results.Clear();
                foreach (var result in results)
                {
                    Results.Add(result);
                }

                _appliedSearchText = appliedOptions.Query ?? string.Empty;
                _appliedIsMatchCase = appliedOptions.IsMatchCase;
                _appliedScope = appliedOptions.Scope;
                _appliedWorkbookName = _excelService.GetActiveWorkbookName();
                _appliedSheetName = _excelService.GetActiveSheetName();
                UpdateResultSummary(results, appliedOptions);

                if (_selectFirstResultWhenApplied)
                {
                    _selectFirstResultWhenApplied = false;
                    SelectNextResult();
                }

                ReplaceAllCommand.RaiseCanExecuteChanged();
                ReplaceSelectedCommand.RaiseCanExecuteChanged();
            });
        }

        private void ReplaceSelectedResult()
        {
            if (SelectedResult == null || string.IsNullOrEmpty(SearchText))
            {
                return;
            }

            _excelService.ReplaceMatch(SelectedResult, BuildSearchOptions(), ReplaceText ?? string.Empty);
            ExecuteSearch();
        }

        private void ReplaceAllResults()
        {
            if (Results.Count == 0 || string.IsNullOrEmpty(SearchText))
            {
                return;
            }

            _excelService.ReplaceAllMatches(BuildSearchOptions(), ReplaceText ?? string.Empty);
            ExecuteSearch();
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

        private void SelectNextResult()
        {
            MoveResultSelection(1);
            ResultSelectionAdvanced?.Invoke(this, EventArgs.Empty);
        }

        private void UpdateResultSummary(
            IReadOnlyList<SearchResultItem> results,
            SearchMatchOptions appliedOptions)
        {
            if (appliedOptions == null || string.IsNullOrWhiteSpace(appliedOptions.Query))
            {
                ResultSummaryText = string.Empty;
                return;
            }

            var resultCount = results?.Count ?? 0;
            if (appliedOptions.Scope == SearchScope.Workbook)
            {
                var sheetCount = (results ?? Array.Empty<SearchResultItem>())
                    .Select(item => item.SheetName)
                    .Where(sheetName => !string.IsNullOrWhiteSpace(sheetName))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .Count();
                ResultSummaryText = $"{resultCount} results in {sheetCount} sheets";
                return;
            }

            ResultSummaryText = $"{resultCount} results";
        }

        private void OnWorkbookCatalogChanged(object sender, EventArgs e)
        {
            SyncSelectedResultWithActiveContext();
        }

        private void OnSheetCatalogChanged(object sender, EventArgs e)
        {
            SyncSelectedResultWithActiveContext();

            if (_disposed ||
                _scope != SearchScope.Sheet ||
                string.IsNullOrWhiteSpace(SearchText))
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

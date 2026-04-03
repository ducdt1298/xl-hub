using System;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows.Threading;
using XlSpeedUp.Models;
using XlSpeedUp.Services;

namespace XlSpeedUp.ViewModels
{
    internal sealed class NavigatorViewModel : BaseViewModel, IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly PaneStateService _paneStateService;
        private readonly Dispatcher _dispatcher;
        private WorkbookItem _activeWorkbook;
        private SheetItem _activeSheet;
        private bool _showHiddenSheets;
        private bool _disposed;

        public NavigatorViewModel(ExcelInteropService excelService, PaneStateService paneStateService)
        {
            _excelService = excelService;
            _paneStateService = paneStateService;
            _dispatcher = Dispatcher.CurrentDispatcher;

            Workbooks = new ObservableCollection<WorkbookItem>();
            Sheets = new ObservableCollection<SheetItem>();

            SwitchWorkbookCommand = new RelayCommand(
                parameter => _excelService.ActivateWorkbook((parameter as WorkbookItem)?.Name),
                parameter => parameter is WorkbookItem);

            CloseWorkbookCommand = new RelayCommand(
                parameter => _excelService.CloseWorkbook((parameter as WorkbookItem)?.Name),
                parameter => parameter is WorkbookItem && CanCloseWorkbook);

            SwitchSheetCommand = new RelayCommand(
                parameter => _excelService.ActivateSheet((parameter as SheetItem)?.Name),
                parameter => parameter is SheetItem);

            _excelService.WorkbookCatalogChanged += OnWorkbookCatalogChanged;
            _excelService.SheetCatalogChanged += OnSheetCatalogChanged;
            _paneStateService.StateChanged += OnPaneStateChanged;

            _showHiddenSheets = _paneStateService.CurrentState.ShowHiddenSheets;
            RefreshWorkbooks();
            RefreshSheets();
        }

        public ObservableCollection<WorkbookItem> Workbooks { get; }

        public ObservableCollection<SheetItem> Sheets { get; }

        public RelayCommand SwitchWorkbookCommand { get; }

        public RelayCommand CloseWorkbookCommand { get; }

        public RelayCommand SwitchSheetCommand { get; }

        public WorkbookItem ActiveWorkbook
        {
            get => _activeWorkbook;
            private set => SetProperty(ref _activeWorkbook, value);
        }

        public SheetItem ActiveSheet
        {
            get => _activeSheet;
            private set => SetProperty(ref _activeSheet, value);
        }

        public bool ShowHiddenSheets
        {
            get => _showHiddenSheets;
            set
            {
                if (SetProperty(ref _showHiddenSheets, value))
                {
                    _paneStateService.UpdateShowHiddenSheets(value);
                    RefreshSheets();
                }
            }
        }

        public bool CanCloseWorkbook => Workbooks.Count > 1;

        public void RefreshWorkbooks()
        {
            if (_disposed)
            {
                return;
            }

            var items = _excelService.GetAllWorkbooks();
            RunOnDispatcher(() =>
            {
                Workbooks.Clear();
                foreach (var item in items)
                {
                    Workbooks.Add(item);
                }

                ActiveWorkbook = Workbooks.FirstOrDefault(item => item.IsActive);
                OnPropertyChanged(nameof(CanCloseWorkbook));
                CloseWorkbookCommand.RaiseCanExecuteChanged();
            });
        }

        public void RefreshSheets()
        {
            if (_disposed)
            {
                return;
            }

            var items = _excelService.GetAllSheets(ShowHiddenSheets);
            RunOnDispatcher(() =>
            {
                Sheets.Clear();
                foreach (var item in items)
                {
                    Sheets.Add(item);
                }

                ActiveSheet = Sheets.FirstOrDefault(item => item.IsActive);
            });
        }

        public void MoveSheet(int oldIndex, int newIndex)
        {
            _excelService.MoveSheet(oldIndex, newIndex);
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _excelService.WorkbookCatalogChanged -= OnWorkbookCatalogChanged;
            _excelService.SheetCatalogChanged -= OnSheetCatalogChanged;
            _paneStateService.StateChanged -= OnPaneStateChanged;
        }

        private void OnWorkbookCatalogChanged(object sender, EventArgs e)
        {
            RefreshWorkbooks();
        }

        private void OnSheetCatalogChanged(object sender, EventArgs e)
        {
            RefreshSheets();
        }

        private void OnPaneStateChanged(object sender, EventArgs e)
        {
            var showHidden = _paneStateService.CurrentState.ShowHiddenSheets;
            if (_showHiddenSheets != showHidden)
            {
                RunOnDispatcher(() =>
                {
                    _showHiddenSheets = showHidden;
                    OnPropertyChanged(nameof(ShowHiddenSheets));
                    RefreshSheets();
                });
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

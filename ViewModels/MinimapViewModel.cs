using System;
using System.Threading;
using System.Windows.Threading;
using XlHub.Models;
using XlHub.Services;

namespace XlHub.ViewModels
{
    /// <summary>
    /// Backs the VS Code-style minimap panel: samples the active sheet's data/shape layout,
    /// keeps a live viewport rectangle via a lightweight poll, and scrolls Excel on click.
    /// One instance per Excel window (owned by <see cref="NavigatorViewModel"/>).
    /// </summary>
    internal sealed class MinimapViewModel : BaseViewModel, IDisposable
    {
        private const int ResampleDebounceMilliseconds = 350;
        private const int ViewportPollMilliseconds = 300;
        private const int ScrubThrottleMilliseconds = 55;

        private readonly ExcelInteropService _excelService;
        private readonly PaneStateService _paneStateService;
        private readonly Dispatcher _dispatcher;
        private readonly DispatcherTimer _resampleTimer;
        private readonly DispatcherTimer _viewportTimer;
        private readonly DispatcherTimer _scrubTimer;
        private int _scrubRow;
        private bool _hasPendingScrub;

        private SheetMap _currentMap;
        private bool _isMinimapVisible;
        private bool _isPaneShown = true;
        private int? _windowHandle;
        private long _requestId;
        private bool _disposed;

        public MinimapViewModel(ExcelInteropService excelService, PaneStateService paneStateService)
        {
            _excelService = excelService ?? throw new ArgumentNullException(nameof(excelService));
            _paneStateService = paneStateService ?? throw new ArgumentNullException(nameof(paneStateService));
            _dispatcher = Dispatcher.CurrentDispatcher;

            _isMinimapVisible = _paneStateService.CurrentState.ShowMinimap;

            _resampleTimer = new DispatcherTimer(DispatcherPriority.Background, _dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(ResampleDebounceMilliseconds)
            };
            _resampleTimer.Tick += OnResampleTick;

            _viewportTimer = new DispatcherTimer(DispatcherPriority.Background, _dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(ViewportPollMilliseconds)
            };
            _viewportTimer.Tick += OnViewportTick;

            _scrubTimer = new DispatcherTimer(DispatcherPriority.Background, _dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(ScrubThrottleMilliseconds)
            };
            _scrubTimer.Tick += OnScrubTick;

            _excelService.SheetCatalogChanged += OnSheetCatalogChanged;
            _excelService.ActiveWindowChanged += OnActiveWindowChanged;
            _excelService.ActiveSheetDataChanged += OnActiveSheetDataChanged;
            _paneStateService.StateChanged += OnPaneStateChanged;

            UpdateViewportPollState();
        }

        public SheetMap CurrentMap
        {
            get => _currentMap;
            private set
            {
                if (SetProperty(ref _currentMap, value))
                {
                    OnPropertyChanged(nameof(HasMap));
                    OnPropertyChanged(nameof(IsEmpty));
                }
            }
        }

        public bool IsMinimapVisible
        {
            get => _isMinimapVisible;
            private set => SetProperty(ref _isMinimapVisible, value);
        }

        public bool HasMap => _currentMap != null && !_currentMap.IsEmpty;

        public bool IsEmpty => _currentMap == null || _currentMap.IsEmpty;

        public void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
            if (IsMinimapVisible)
            {
                ScheduleResample();
                UpdateViewportPollState();
            }
        }

        /// <summary>
        /// Called by the host when the minimap pane is actually shown/hidden, so polling stops
        /// while the pane is collapsed even if the feature is still enabled.
        /// </summary>
        public void SetPaneShown(bool shown)
        {
            RunOnDispatcher(() =>
            {
                if (_isPaneShown == shown)
                {
                    return;
                }

                _isPaneShown = shown;
                if (shown && IsMinimapVisible)
                {
                    ScheduleResample();
                }

                UpdateViewportPollState();
            });
        }

        /// <summary>
        /// Scrolls Excel vertically to the clicked row and selects it (plain click).
        /// </summary>
        public void JumpToRow(int row)
        {
            if (_disposed)
            {
                return;
            }

            _excelService.ScrollToSheetRow(row, select: true);
        }

        /// <summary>
        /// Continuous vertical scroll target while the user drags across the minimap. Throttled so
        /// Excel scrolls smoothly without flooding the macro queue; does not change the selection.
        /// </summary>
        public void ScrubTo(int row)
        {
            if (_disposed)
            {
                return;
            }

            _scrubRow = row;
            _hasPendingScrub = true;

            if (!_scrubTimer.IsEnabled)
            {
                FlushScrub();
                _scrubTimer.Start();
            }
        }

        private void OnScrubTick(object sender, EventArgs e)
        {
            if (_hasPendingScrub)
            {
                FlushScrub();
            }
            else
            {
                _scrubTimer.Stop();
            }
        }

        private void FlushScrub()
        {
            _hasPendingScrub = false;
            if (_disposed)
            {
                return;
            }

            _excelService.ScrollToSheetRow(_scrubRow, select: false);
        }

        private void OnSheetCatalogChanged(object sender, EventArgs e) => ScheduleResample();

        private void OnActiveWindowChanged(object sender, EventArgs e) => ScheduleResample();

        private void OnActiveSheetDataChanged(object sender, EventArgs e) => ScheduleResample();

        private void OnPaneStateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (e.ChangeKind != PaneStateChangeKind.ShowMinimap)
            {
                return;
            }

            RunOnDispatcher(() =>
            {
                IsMinimapVisible = _paneStateService.CurrentState.ShowMinimap;
                if (IsMinimapVisible)
                {
                    ScheduleResample();
                }
                else
                {
                    _resampleTimer.Stop();
                }

                UpdateViewportPollState();
            });
        }

        private void ScheduleResample()
        {
            RunOnDispatcher(() =>
            {
                if (_disposed || !IsMinimapVisible || !_isPaneShown)
                {
                    return;
                }

                _resampleTimer.Stop();
                _resampleTimer.Start();
            });
        }

        private void OnResampleTick(object sender, EventArgs e)
        {
            _resampleTimer.Stop();
            if (_disposed || !IsMinimapVisible || !_isPaneShown || !IsCurrentWindowActive())
            {
                return;
            }

            var requestId = Interlocked.Increment(ref _requestId);
            _excelService.RequestActiveSheetMapProgressive(requestId, map => RunOnDispatcher(() => ApplyMap(requestId, map)));
        }

        private void ApplyMap(long requestId, SheetMap map)
        {
            if (_disposed || map == null)
            {
                return;
            }

            // Progressive sampling publishes MANY partial maps for the SAME request id — accept them
            // all (each is a fuller snapshot). Only drop results from a superseded (older) request.
            if (Interlocked.Read(ref _requestId) != requestId)
            {
                return;
            }

            CurrentMap = map;
        }

        private void OnViewportTick(object sender, EventArgs e)
        {
            if (_disposed || !IsMinimapVisible || !_isPaneShown || _currentMap == null || !IsCurrentWindowActive())
            {
                return;
            }

            var requestId = Interlocked.Read(ref _requestId);
            _excelService.RequestActiveViewport(requestId, sample => RunOnDispatcher(() => ApplyViewport(sample)));
        }

        private void ApplyViewport(SheetViewportSample sample)
        {
            if (_disposed || sample == null)
            {
                return;
            }

            var map = _currentMap;
            if (map == null || sample.RowCount <= 0)
            {
                return;
            }

            // Only project if the sample still describes the sheet the current map represents.
            if (!string.Equals(map.SheetName, sample.SheetName, StringComparison.Ordinal) ||
                !string.Equals(map.WorkbookKey, sample.WorkbookKey, StringComparison.Ordinal))
            {
                return;
            }

            map.Viewport = SheetMapBuilder.ProjectViewport(map, sample.FirstRow, sample.RowCount);

            // Re-raise so the canvas redraws the viewport overlay without a full re-sample.
            OnPropertyChanged(nameof(CurrentMap));
        }

        private void UpdateViewportPollState()
        {
            if (IsMinimapVisible && _isPaneShown && !_disposed)
            {
                if (!_viewportTimer.IsEnabled)
                {
                    _viewportTimer.Start();
                }
            }
            else
            {
                _viewportTimer.Stop();
            }
        }

        private bool IsCurrentWindowActive()
        {
            if (!_windowHandle.HasValue)
            {
                return false;
            }

            var activeWindowHandle = _excelService.GetActiveWindowHandle();
            return activeWindowHandle.HasValue && activeWindowHandle.Value == _windowHandle.Value;
        }

        private void RunOnDispatcher(Action action)
        {
            if (_dispatcher == null || _dispatcher.CheckAccess())
            {
                action();
            }
            else
            {
                _dispatcher.BeginInvoke(action);
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;

            _excelService.SheetCatalogChanged -= OnSheetCatalogChanged;
            _excelService.ActiveWindowChanged -= OnActiveWindowChanged;
            _excelService.ActiveSheetDataChanged -= OnActiveSheetDataChanged;
            _paneStateService.StateChanged -= OnPaneStateChanged;

            _resampleTimer.Stop();
            _resampleTimer.Tick -= OnResampleTick;
            _viewportTimer.Stop();
            _viewportTimer.Tick -= OnViewportTick;
            _scrubTimer.Stop();
            _scrubTimer.Tick -= OnScrubTick;
        }
    }
}

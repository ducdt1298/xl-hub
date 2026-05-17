using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using XlHub.Services;

namespace XlHub.UI.Controls
{
    public partial class MainNavigatorControl : UserControl
    {
        private int? _windowHandle;
        private bool _isPaneRatioApplied;
        private bool _isApplyingPaneRatio;
        private bool _hasPendingSharedPaneRatio;
        private bool _isUserDraggingPaneRatio;
        private bool _hasPendingInteractionRestore;
        private bool _pendingInteractionFocusRestore;
        private int _interactionRestoreVersion;
        private bool _isSelectedTabApplied;
        private bool _isApplyingSelectedTab;
        private bool _isHorizontalLayout;
        private DispatcherTimer _performanceTimer;
        private Process _currentProcess;
        private DateTime _lastPerformanceSampleUtc;
        private TimeSpan _lastTotalProcessorTime;
        private bool _hasPerformanceSample;
        private ColumnDefinition _workbookPaneColumn;
        private ColumnDefinition _sheetPaneColumn;

        public MainNavigatorControl()
        {
            InitializeComponent();
        }

        internal void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
            NotesTabPanel?.AttachWindowHandle(windowHandle);
            if (IsLoaded)
            {
                ApplyNavigatorLayout();
            }
        }

        internal void RefreshNavigatorLayout()
        {
            if (IsLoaded)
            {
                ApplyNavigatorLayout();
            }
        }

        internal void MarkSharedPaneRatioDirty()
        {
            _hasPendingSharedPaneRatio = true;
        }

        internal void ApplySharedPaneRatioIfNeeded()
        {
            if (AddInContext.PaneStateService != null)
            {
                if (!_isPaneRatioApplied)
                {
                    ApplyPaneRatio(AddInContext.PaneStateService.CurrentState.WorkbookPaneRatio);
                    _isPaneRatioApplied = true;
                    _hasPendingSharedPaneRatio = false;
                }
                else if (_hasPendingSharedPaneRatio && IsCurrentWindowActive())
                {
                    ApplyPaneRatio(AddInContext.PaneStateService.CurrentState.WorkbookPaneRatio);
                    _hasPendingSharedPaneRatio = false;
                    RestoreTabInteractionAfterResize();
                }
            }

            NotesTabPanel?.ApplySharedNotesPaneRatioIfNeeded();
        }

        internal void RestoreTabInteractionAfterResize(bool restoreFocus = false)
        {
            ScheduleInteractionRestore(restoreFocus);
        }

        internal void ActivateSearchTabAndFocusInput()
        {
            ApplySelectedTabKey(NavigatorTabKeys.Search);
            AddInContext.PaneStateService?.UpdateSelectedTabKey(NavigatorTabKeys.Search, _windowHandle);
            SearchTabPanel?.FocusSearchInput();
        }

        internal void ActivateNavigatorTab()
        {
            ApplySelectedTabKey(NavigatorTabKeys.Navigator);
            AddInContext.PaneStateService?.UpdateSelectedTabKey(NavigatorTabKeys.Navigator, _windowHandle);
        }

        internal void CancelPendingInteractionRestore()
        {
            _interactionRestoreVersion++;
            _hasPendingInteractionRestore = false;
            _pendingInteractionFocusRestore = false;
        }

        private void MainNavigatorControl_Loaded(object sender, RoutedEventArgs e)
        {
            if (AddInContext.PaneStateService == null)
            {
                return;
            }

            if (_windowHandle.HasValue)
            {
                NotesTabPanel?.AttachWindowHandle(_windowHandle.Value);
            }

            AddInContext.PaneStateService.StateChanged -= PaneStateService_StateChanged;
            AddInContext.PaneStateService.StateChanged += PaneStateService_StateChanged;

            ApplyNavigatorLayout();
            ApplyTabVisibility();
            ApplySharedPaneRatioIfNeeded();

            if (!_isSelectedTabApplied)
            {
                ApplySelectedTabKey(ResolveSelectedTabKeyFromState());
                _isSelectedTabApplied = true;
            }

            StartPerformanceMonitor();
        }

        private void MainNavigatorControl_Unloaded(object sender, RoutedEventArgs e)
        {
            StopPerformanceMonitor();

            if (AddInContext.PaneStateService != null)
            {
                AddInContext.PaneStateService.StateChanged -= PaneStateService_StateChanged;
            }
        }

        private void PaneSplitter_DragStarted(object sender, DragStartedEventArgs e)
        {
            _isUserDraggingPaneRatio = true;
        }

        private void PaneSplitter_DragCompleted(object sender, DragCompletedEventArgs e)
        {
            _isUserDraggingPaneRatio = false;

            if (Mouse.Captured != null)
            {
                Mouse.Capture(null);
            }

            if (_isApplyingPaneRatio)
            {
                RestoreTabInteractionAfterResize(restoreFocus: true);
                return;
            }

            Dispatcher.BeginInvoke(
                new Action(SaveWorkbookPaneRatio),
                DispatcherPriority.Background);
            RestoreTabInteractionAfterResize(restoreFocus: true);
        }

        private void SaveWorkbookPaneRatio()
        {
            UpdateLayout();

            double ratio;
            if (_isHorizontalLayout && _workbookPaneColumn != null && _sheetPaneColumn != null)
            {
                var totalWidth = _workbookPaneColumn.ActualWidth + _sheetPaneColumn.ActualWidth;
                if (totalWidth <= 0) return;
                ratio = _workbookPaneColumn.ActualWidth / totalWidth;
            }
            else
            {
                var totalHeight = WorkbookPaneRow.ActualHeight + SheetPaneRow.ActualHeight;
                if (totalHeight <= 0) return;
                ratio = WorkbookPaneRow.ActualHeight / totalHeight;
            }

            AddInContext.PaneStateService?.UpdateWorkbookPaneRatio(ratio, _windowHandle);
        }

        private void PaneStateService_StateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (AddInContext.PaneStateService == null ||
                (e.SourceWindowHandle.HasValue &&
                 _windowHandle.HasValue &&
                 e.SourceWindowHandle.Value == _windowHandle.Value))
            {
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.SelectedTabKey)
            {
                ApplySelectedTabKey(AddInContext.PaneStateService.CurrentState.SelectedTabKey);
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.ShowNotesTab ||
                e.ChangeKind == PaneStateChangeKind.ShowWorkspacesTab)
            {
                ApplyTabVisibility();
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.AutoPortraitMode)
            {
                ApplyNavigatorLayout();
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.ShowPerformanceMonitor ||
                e.ChangeKind == PaneStateChangeKind.PerformanceMonitorIntervalSeconds)
            {
                ApplyPerformanceMonitorSettings();
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.WorkbookPaneRatio)
            {
                if (IsCurrentWindowActive())
                {
                    _hasPendingSharedPaneRatio = false;
                    ApplyPaneRatio(AddInContext.PaneStateService.CurrentState.WorkbookPaneRatio);
                    RestoreTabInteractionAfterResize();
                }
                else
                {
                    MarkSharedPaneRatioDirty();
                }
            }
        }

        private void RootTabControl_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            CancelPendingInteractionRestore();
            ClearStaleInteractionState();
        }

        private void NavigatorRoot_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            CancelPendingInteractionRestore();
            ClearStaleInteractionState();
        }

        private void RootTabControl_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!ReferenceEquals(e.OriginalSource, RootTabControl) ||
                _isApplyingSelectedTab)
            {
                return;
            }

            AddInContext.PaneStateService?.UpdateSelectedTabKey(GetSelectedTabKey(), _windowHandle);
        }

        private void ApplyPaneRatio(double ratio)
        {
            ratio = Math.Max(0.15, Math.Min(0.85, ratio));

            _isApplyingPaneRatio = true;
            try
            {
                if (_isHorizontalLayout && _workbookPaneColumn != null && _sheetPaneColumn != null)
                {
                    _workbookPaneColumn.Width = new GridLength(ratio, GridUnitType.Star);
                    _sheetPaneColumn.Width = new GridLength(1 - ratio, GridUnitType.Star);
                }
                else
                {
                    WorkbookPaneRow.Height = new GridLength(ratio, GridUnitType.Star);
                    SheetPaneRow.Height = new GridLength(1 - ratio, GridUnitType.Star);
                }
            }
            finally
            {
                _isApplyingPaneRatio = false;
            }
        }

        private void ApplyNavigatorLayout()
        {
            var state = AddInContext.PaneStateService?.CurrentState;
            if (state == null) return;

            var shouldBeHorizontal = state.AutoPortraitMode &&
                                     _windowHandle.HasValue &&
                                     MonitorHelper.IsPortraitMonitor(_windowHandle.Value);

            if (shouldBeHorizontal && !_isHorizontalLayout)
            {
                SwitchToHorizontalLayout();
            }
            else if (!shouldBeHorizontal && _isHorizontalLayout)
            {
                SwitchToVerticalLayout();
            }
        }

        private void SwitchToHorizontalLayout()
        {
            var ratio = AddInContext.PaneStateService?.CurrentState.WorkbookPaneRatio ?? 0.4;
            ratio = Math.Max(0.15, Math.Min(0.85, ratio));

            NavigatorGrid.RowDefinitions.Clear();
            NavigatorGrid.ColumnDefinitions.Clear();

            NavigatorGrid.RowDefinitions.Add(new RowDefinition());

            _workbookPaneColumn = new ColumnDefinition { Width = new GridLength(ratio, GridUnitType.Star), MinWidth = 90 };
            _sheetPaneColumn = new ColumnDefinition { Width = new GridLength(1 - ratio, GridUnitType.Star), MinWidth = 120 };
            NavigatorGrid.ColumnDefinitions.Add(_workbookPaneColumn);
            NavigatorGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            NavigatorGrid.ColumnDefinitions.Add(_sheetPaneColumn);

            Grid.SetRow(WorkbookPanel, 0); Grid.SetColumn(WorkbookPanel, 0);
            Grid.SetRow(PaneSplitter, 0); Grid.SetColumn(PaneSplitter, 1);
            Grid.SetRow(SheetPanel, 0); Grid.SetColumn(SheetPanel, 2);

            PaneSplitter.SetValue(FrameworkElement.WidthProperty, 6.0);
            PaneSplitter.SetValue(FrameworkElement.HeightProperty, double.NaN);
            PaneSplitter.SetValue(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            PaneSplitter.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Stretch);
            PaneSplitter.ResizeDirection = GridResizeDirection.Columns;

            _isHorizontalLayout = true;
        }

        private void SwitchToVerticalLayout()
        {
            var ratio = AddInContext.PaneStateService?.CurrentState.WorkbookPaneRatio ?? 0.4;
            ratio = Math.Max(0.15, Math.Min(0.85, ratio));

            NavigatorGrid.ColumnDefinitions.Clear();
            NavigatorGrid.RowDefinitions.Clear();

            WorkbookPaneRow.Height = new GridLength(ratio, GridUnitType.Star);
            SheetPaneRow.Height = new GridLength(1 - ratio, GridUnitType.Star);
            NavigatorGrid.RowDefinitions.Add(WorkbookPaneRow);
            NavigatorGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            NavigatorGrid.RowDefinitions.Add(SheetPaneRow);

            Grid.SetRow(WorkbookPanel, 0); Grid.SetColumn(WorkbookPanel, 0);
            Grid.SetRow(PaneSplitter, 1); Grid.SetColumn(PaneSplitter, 0);
            Grid.SetRow(SheetPanel, 2); Grid.SetColumn(SheetPanel, 0);

            PaneSplitter.ClearValue(FrameworkElement.WidthProperty);
            PaneSplitter.ClearValue(FrameworkElement.HeightProperty);
            PaneSplitter.ClearValue(FrameworkElement.HorizontalAlignmentProperty);
            PaneSplitter.ClearValue(FrameworkElement.VerticalAlignmentProperty);
            PaneSplitter.ResizeDirection = GridResizeDirection.Rows;

            _isHorizontalLayout = false;
            _workbookPaneColumn = null;
            _sheetPaneColumn = null;
        }

        private void ScheduleInteractionRestore(bool restoreFocus)
        {
            _hasPendingInteractionRestore = true;
            _pendingInteractionFocusRestore = _pendingInteractionFocusRestore || restoreFocus;
            var scheduledVersion = ++_interactionRestoreVersion;

            Dispatcher.BeginInvoke(
                new Action(() =>
                {
                    if (!_hasPendingInteractionRestore ||
                        scheduledVersion != _interactionRestoreVersion)
                    {
                        return;
                    }

                    var shouldRestoreFocus = _pendingInteractionFocusRestore;
                    _hasPendingInteractionRestore = false;
                    _pendingInteractionFocusRestore = false;

                    ClearStaleInteractionState();

                    if (!shouldRestoreFocus ||
                        RootTabControl == null ||
                        !IsLoaded ||
                        !IsVisible ||
                        Mouse.LeftButton == MouseButtonState.Pressed ||
                        HasMeaningfulFocusWithinNavigator())
                    {
                        return;
                    }

                    RootTabControl.Focus();
                    Keyboard.Focus(RootTabControl);
                }),
                DispatcherPriority.Background);
        }

        private void ClearStaleInteractionState()
        {
            var hadActivePaneRatioDrag = _isUserDraggingPaneRatio;
            _isUserDraggingPaneRatio = false;

            if (!hadActivePaneRatioDrag && Mouse.Captured == null)
            {
                return;
            }

            if (Mouse.Captured != null)
            {
                Mouse.Capture(null);
            }
        }

        private bool HasMeaningfulFocusWithinNavigator()
        {
            if (Keyboard.FocusedElement is not DependencyObject focusedElement)
            {
                return false;
            }

            return IsDescendantOf(RootTabControl, focusedElement) &&
                   FindAncestor<GridSplitter>(focusedElement) == null;
        }

        private bool IsCurrentWindowActive()
        {
            if (!_windowHandle.HasValue)
            {
                return false;
            }

            var activeWindowHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
            return activeWindowHandle.HasValue &&
                   activeWindowHandle.Value == _windowHandle.Value;
        }

        private void ApplyTabVisibility()
        {
            if (AddInContext.PaneStateService == null ||
                NotesTabItem == null ||
                WorkspacesTabItem == null)
            {
                return;
            }

            var state = AddInContext.PaneStateService.CurrentState;
            NotesTabItem.Visibility = state.ShowNotesTab ? Visibility.Visible : Visibility.Collapsed;
            WorkspacesTabItem.Visibility = state.ShowWorkspacesTab ? Visibility.Visible : Visibility.Collapsed;

            var resolvedKey = ResolveSelectedTabKeyFromState();
            if (!string.Equals(state.SelectedTabKey, resolvedKey, StringComparison.OrdinalIgnoreCase))
            {
                AddInContext.PaneStateService.UpdateSelectedTabKey(resolvedKey, _windowHandle);
            }

            ApplySelectedTabKey(resolvedKey);
        }

        private string ResolveSelectedTabKeyFromState()
        {
            var selectedTabKey = NavigatorTabKeys.Normalize(
                AddInContext.PaneStateService?.CurrentState.SelectedTabKey);
            return IsTabVisible(selectedTabKey)
                ? selectedTabKey
                : NavigatorTabKeys.Navigator;
        }

        private void StartPerformanceMonitor()
        {
            if (_performanceTimer == null)
            {
                _performanceTimer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher);
                _performanceTimer.Tick += PerformanceTimer_Tick;
            }

            _currentProcess = Process.GetCurrentProcess();
            _hasPerformanceSample = false;
            ApplyPerformanceMonitorSettings();
        }

        private void StopPerformanceMonitor()
        {
            if (_performanceTimer != null)
            {
                _performanceTimer.Stop();
            }

            _currentProcess?.Dispose();
            _currentProcess = null;
            _hasPerformanceSample = false;
        }

        private void PerformanceTimer_Tick(object sender, EventArgs e)
        {
            UpdatePerformanceMonitor();
        }

        private void ApplyPerformanceMonitorSettings()
        {
            var state = AddInContext.PaneStateService?.CurrentState;
            var showPerformanceMonitor = state?.ShowPerformanceMonitor ?? true;

            if (PerformanceMonitorBar != null)
            {
                PerformanceMonitorBar.Visibility = showPerformanceMonitor
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }

            if (_performanceTimer == null)
            {
                return;
            }

            if (!showPerformanceMonitor)
            {
                _performanceTimer.Stop();
                _hasPerformanceSample = false;
                if (PerformanceMonitorText != null)
                {
                    PerformanceMonitorText.Text = "Excel RAM -- | CPU --";
                    PerformanceMonitorText.ToolTip = null;
                }

                return;
            }

            var intervalSeconds = PaneState.ClampPerformanceMonitorIntervalSeconds(
                state?.PerformanceMonitorIntervalSeconds ?? PaneState.DefaultPerformanceMonitorIntervalSeconds);
            _performanceTimer.Interval = TimeSpan.FromSeconds(intervalSeconds);
            UpdatePerformanceMonitor();
            _performanceTimer.Start();
        }

        private void UpdatePerformanceMonitor()
        {
            if (PerformanceMonitorText == null)
            {
                return;
            }

            try
            {
                var process = _currentProcess ?? Process.GetCurrentProcess();
                _currentProcess = process;
                process.Refresh();

                var now = DateTime.UtcNow;
                var totalProcessorTime = process.TotalProcessorTime;
                var cpuPercent = 0d;
                if (_hasPerformanceSample)
                {
                    var elapsedMilliseconds = Math.Max(1d, (now - _lastPerformanceSampleUtc).TotalMilliseconds);
                    var processorMilliseconds = Math.Max(0d, (totalProcessorTime - _lastTotalProcessorTime).TotalMilliseconds);
                    cpuPercent = processorMilliseconds / elapsedMilliseconds / Math.Max(1, Environment.ProcessorCount) * 100d;
                }

                _lastPerformanceSampleUtc = now;
                _lastTotalProcessorTime = totalProcessorTime;
                _hasPerformanceSample = true;

                var excelRamBytes = process.WorkingSet64;
                PerformanceMonitorText.Text = $"Excel RAM {FormatBytes(excelRamBytes)} | CPU {Math.Min(999d, cpuPercent):0}%";
                PerformanceMonitorText.ToolTip =
                    $"Excel RAM: {FormatBytes(excelRamBytes)}\n" +
                    $"CPU: {Math.Min(999d, cpuPercent):0}%";
                PerformanceMonitorText.Foreground = ResolvePerformanceMonitorBrush(excelRamBytes, cpuPercent);
            }
            catch (Exception)
            {
                PerformanceMonitorText.Text = "Excel RAM -- | CPU --";
                PerformanceMonitorText.ToolTip = "Performance metrics are not available right now.";
            }
        }

        private Brush ResolvePerformanceMonitorBrush(long excelRamBytes, double cpuPercent)
        {
            if (excelRamBytes >= 3L * 1024L * 1024L * 1024L || cpuPercent >= 60d)
            {
                return FindResource("NavigatorDangerBrush") as Brush ?? Brushes.DarkRed;
            }

            if (excelRamBytes >= 1536L * 1024L * 1024L || cpuPercent >= 30d)
            {
                return FindResource("NavigatorTextBrush") as Brush ?? Brushes.Black;
            }

            return FindResource("NavigatorMutedBrush") as Brush ?? Brushes.Gray;
        }

        private static string FormatBytes(long bytes)
        {
            var value = Math.Max(0d, bytes);
            const double megabyte = 1024d * 1024d;
            const double gigabyte = 1024d * megabyte;
            return value >= gigabyte
                ? $"{value / gigabyte:0.0} GB"
                : $"{value / megabyte:0} MB";
        }

        private void ApplySelectedTabKey(string selectedTabKey)
        {
            if (RootTabControl == null)
            {
                return;
            }

            var targetTabItem = GetTabItemByKey(selectedTabKey);
            if (targetTabItem == null || targetTabItem.Visibility != Visibility.Visible)
            {
                targetTabItem = NavigatorTabItem;
            }

            _isApplyingSelectedTab = true;
            try
            {
                RootTabControl.SelectedItem = targetTabItem;
            }
            finally
            {
                _isApplyingSelectedTab = false;
            }
        }

        private string GetSelectedTabKey()
        {
            return RootTabControl?.SelectedItem is TabItem selectedTabItem
                ? GetTabKey(selectedTabItem)
                : NavigatorTabKeys.Navigator;
        }

        private bool IsTabVisible(string tabKey)
        {
            var tabItem = GetTabItemByKey(tabKey);
            return tabItem != null && tabItem.Visibility == Visibility.Visible;
        }

        private TabItem GetTabItemByKey(string tabKey)
        {
            switch (NavigatorTabKeys.Normalize(tabKey))
            {
                case NavigatorTabKeys.Search:
                    return SearchTabItem;
                case NavigatorTabKeys.Notes:
                    return NotesTabItem;
                case NavigatorTabKeys.Workspaces:
                    return WorkspacesTabItem;
                default:
                    return NavigatorTabItem;
            }
        }

        private string GetTabKey(TabItem tabItem)
        {
            if (ReferenceEquals(tabItem, SearchTabItem))
            {
                return NavigatorTabKeys.Search;
            }

            if (ReferenceEquals(tabItem, NotesTabItem))
            {
                return NavigatorTabKeys.Notes;
            }

            if (ReferenceEquals(tabItem, WorkspacesTabItem))
            {
                return NavigatorTabKeys.Workspaces;
            }

            return NavigatorTabKeys.Navigator;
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

        private static bool IsDescendantOf(DependencyObject ancestor, DependencyObject current)
        {
            while (current != null)
            {
                if (ReferenceEquals(current, ancestor))
                {
                    return true;
                }

                current = GetParentObject(current);
            }

            return false;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using ExcelDna.Integration.CustomUI;

namespace XlHub.Services
{
    internal sealed class PaneStateService : IDisposable
    {
        private const int SaveThrottleMilliseconds = 250;

        private readonly string _stateFilePath;
        private readonly object _syncRoot = new object();
        private readonly Timer _saveTimer;

        private bool _savePending;
        private bool _disposed;

        public PaneStateService()
        {
            var stateDirectory = AppStorageService.GetAppDataDirectory();
            Directory.CreateDirectory(stateDirectory);
            _stateFilePath = Path.Combine(stateDirectory, "pane-state.ini");
            CurrentState = PaneState.Load(_stateFilePath);
            _saveTimer = new Timer(_ => FlushPendingSave(), null, Timeout.Infinite, Timeout.Infinite);
        }

        public event EventHandler<PaneStateChangedEventArgs> StateChanged;

        public PaneState CurrentState { get; private set; }

        public void UpdatePaneVisible(bool isVisible)
        {
            UpdateState(
                state => state.IsPaneVisible = isVisible,
                PaneStateChangeKind.PaneVisibility,
                null);
        }

        public void UpdateDockPosition(MsoCTPDockPosition dockPosition, int? sourceWindowHandle = null)
        {
            UpdateState(
                state => state.DockPosition = dockPosition,
                PaneStateChangeKind.DockPosition,
                sourceWindowHandle);
        }

        public void UpdatePaneWidth(int paneWidth, int? sourceWindowHandle = null)
        {
            UpdateState(
                state => state.PaneWidth = Math.Max(PaneState.MinPaneWidth, paneWidth),
                PaneStateChangeKind.PaneWidth,
                sourceWindowHandle);
        }

        public void UpdateShowHiddenSheets(bool showHiddenSheets)
        {
            UpdateState(
                state => state.ShowHiddenSheets = showHiddenSheets,
                PaneStateChangeKind.ShowHiddenSheets,
                null);
        }

        public void UpdateWorkbookPaneRatio(double workbookPaneRatio, int? sourceWindowHandle = null)
        {
            UpdateState(
                state => state.WorkbookPaneRatio = Math.Max(PaneState.MinWorkbookPaneRatio, Math.Min(PaneState.MaxWorkbookPaneRatio, workbookPaneRatio)),
                PaneStateChangeKind.WorkbookPaneRatio,
                sourceWindowHandle);
        }

        public void UpdateWorkbookOrder(IReadOnlyList<string> workbookOrder)
        {
            UpdateState(
                state => state.WorkbookOrder = (workbookOrder ?? Array.Empty<string>())
                    .Where(item => !string.IsNullOrWhiteSpace(item))
                    .ToArray(),
                PaneStateChangeKind.WorkbookOrder,
                null);
        }

        public void UpdateWorkbookMonitorMode(WorkbookMonitorMode workbookMonitorMode)
        {
            UpdateState(
                state => state.WorkbookMonitorMode = NormalizeWorkbookMonitorMode(workbookMonitorMode),
                PaneStateChangeKind.WorkbookMonitorMode,
                null);
        }

        public void UpdateWorkbookShortcutKeys(string nextKey, string prevKey, string linkedKey, string goToKey, string searchKey, string fitShapeTextKey, string hubPanelKey, string navigatorTabKey, string visualBookmarkKey)
        {
            UpdateState(
                state =>
                {
                    state.NextWorkbookKey = string.IsNullOrWhiteSpace(nextKey)
                        ? PaneState.DefaultNextWorkbookKey
                        : nextKey;
                    state.PrevWorkbookKey = string.IsNullOrWhiteSpace(prevKey)
                        ? PaneState.DefaultPrevWorkbookKey
                        : prevKey;
                    state.LinkedWorkbookKey = string.IsNullOrWhiteSpace(linkedKey)
                        ? PaneState.DefaultLinkedWorkbookKey
                        : linkedKey;
                    state.GoToShortcutKey = string.IsNullOrWhiteSpace(goToKey)
                        ? PaneState.DefaultGoToShortcutKey
                        : goToKey;
                    state.SearchShortcutKey = string.IsNullOrWhiteSpace(searchKey)
                        ? PaneState.DefaultSearchShortcutKey
                        : searchKey;
                    state.FitShapeTextShortcutKey = string.IsNullOrWhiteSpace(fitShapeTextKey)
                        ? PaneState.DefaultFitShapeTextShortcutKey
                        : fitShapeTextKey;
                    state.HubPanelShortcutKey = string.IsNullOrWhiteSpace(hubPanelKey)
                        ? PaneState.DefaultHubPanelShortcutKey
                        : hubPanelKey;
                    state.NavigatorTabShortcutKey = string.IsNullOrWhiteSpace(navigatorTabKey)
                        ? PaneState.DefaultNavigatorTabShortcutKey
                        : navigatorTabKey;
                    state.VisualBookmarkShortcutKey = string.IsNullOrWhiteSpace(visualBookmarkKey)
                        ? PaneState.DefaultVisualBookmarkShortcutKey
                        : visualBookmarkKey;
                },
                PaneStateChangeKind.WorkbookShortcutKeys,
                null);
        }

        public void UpdateWorkbookSyncGroups(IReadOnlyList<WorkbookSyncGroup> groups)
        {
            UpdateState(
                state => state.WorkbookSyncGroups = NormalizeWorkbookSyncGroups(groups).ToArray(),
                PaneStateChangeKind.WorkbookSyncGroups,
                null);
        }

        public void UpdateWorkbookSyncClosePolicy(WorkbookSyncClosePolicy policy)
        {
            UpdateState(
                state => state.WorkbookSyncClosePolicy = NormalizeWorkbookSyncClosePolicy(policy),
                PaneStateChangeKind.WorkbookSyncClosePolicy,
                null);
        }

        public void UpdateSelectedTabKey(string selectedTabKey, int? sourceWindowHandle = null)
        {
            UpdateState(
                state => state.SelectedTabKey = NavigatorTabKeys.Normalize(selectedTabKey),
                PaneStateChangeKind.SelectedTabKey,
                sourceWindowHandle);
        }

        public void UpdatePanelPositionMode(PanelPositionMode mode)
        {
            UpdateState(
                state => state.PanelPositionMode =
                    Enum.IsDefined(typeof(PanelPositionMode), mode) ? mode : PanelPositionMode.Shared,
                PaneStateChangeKind.PanelPositionMode,
                null);
        }

        public void UpdatePerMonitorVisibility(bool enabled)
        {
            UpdateState(
                state => state.PerMonitorVisibility = enabled,
                PaneStateChangeKind.PerMonitorVisibility,
                null);
        }

        public void UpdateMonitorVisible(string deviceName, bool isVisible, int? sourceWindowHandle)
        {
            if (string.IsNullOrEmpty(deviceName))
            {
                return;
            }

            UpdateState(
                state =>
                {
                    state.MonitorVisibility[deviceName] = isVisible;
                    state.IsPaneVisible = state.MonitorVisibility.Values.Any(v => v);
                },
                PaneStateChangeKind.MonitorVisibility,
                sourceWindowHandle);
        }

        public void UpdateShowBookmarksTab(bool enabled)
        {
            UpdateState(
                state => state.ShowBookmarksTab = enabled,
                PaneStateChangeKind.ShowBookmarksTab,
                null);
        }

        public void UpdateBookmarksShowCurrentWorkbookOnly(bool enabled)
        {
            UpdateState(
                state => state.BookmarksShowCurrentWorkbookOnly = enabled,
                PaneStateChangeKind.BookmarksShowCurrentWorkbookOnly,
                null);
        }

        public void UpdateBookmarkThumbnailSize(BookmarkThumbnailSize size)
        {
            UpdateState(
                state => state.BookmarkThumbnailSize =
                    Enum.IsDefined(typeof(BookmarkThumbnailSize), size) ? size : BookmarkThumbnailSize.Medium,
                PaneStateChangeKind.BookmarkThumbnailSize,
                null);
        }

        public void UpdateBookmarkTrackCellPosition(bool enabled)
        {
            UpdateState(
                state => state.BookmarkTrackCellPosition = enabled,
                PaneStateChangeKind.BookmarkTrackCellPosition,
                null);
        }

        public void UpdateShowWorkspacesTab(bool enabled)
        {
            UpdateState(
                state => state.ShowWorkspacesTab = enabled,
                PaneStateChangeKind.ShowWorkspacesTab,
                null);
        }

        public void UpdateShowPerformanceMonitor(bool enabled)
        {
            UpdateState(
                state => state.ShowPerformanceMonitor = enabled,
                PaneStateChangeKind.ShowPerformanceMonitor,
                null);
        }

        public void UpdateShowCopyQaReference(bool enabled)
        {
            UpdateState(
                state => state.ShowCopyQaReference = enabled,
                PaneStateChangeKind.ShowCopyQaReference,
                null);
        }

        public void UpdatePerformanceMonitorIntervalSeconds(int seconds)
        {
            UpdateState(
                state => state.PerformanceMonitorIntervalSeconds = PaneState.ClampPerformanceMonitorIntervalSeconds(seconds),
                PaneStateChangeKind.PerformanceMonitorIntervalSeconds,
                null);
        }

        public void UpdateShowMinimap(bool enabled)
        {
            UpdateState(
                state => state.ShowMinimap = enabled,
                PaneStateChangeKind.ShowMinimap,
                null);
        }

        public void UpdateMinimapWidth(int width, int? sourceWindowHandle = null)
        {
            UpdateState(
                state => state.MinimapWidth = PaneState.ClampMinimapWidth(width),
                PaneStateChangeKind.MinimapWidth,
                sourceWindowHandle);
        }

        public void UpdateMonitorDockPosition(string monitorDeviceName, MsoCTPDockPosition position, int? sourceWindowHandle = null)
        {
            if (string.IsNullOrEmpty(monitorDeviceName))
            {
                return;
            }

            UpdateState(
                state => state.MonitorDockPositions[monitorDeviceName] = position,
                PaneStateChangeKind.MonitorDockPosition,
                sourceWindowHandle);
        }

        public void Dispose()
        {
            PaneState pendingState = null;

            lock (_syncRoot)
            {
                if (_disposed)
                {
                    return;
                }

                _disposed = true;
                _saveTimer.Change(Timeout.Infinite, Timeout.Infinite);

                if (_savePending)
                {
                    pendingState = CurrentState.Clone();
                    _savePending = false;
                }
            }

            _saveTimer.Dispose();

            if (pendingState != null)
            {
                try
                {
                    pendingState.Save(_stateFilePath);
                }
                catch (Exception)
                {
                }
            }
        }

        private void UpdateState(
            Action<PaneState> mutator,
            PaneStateChangeKind changeKind,
            int? sourceWindowHandle)
        {
            lock (_syncRoot)
            {
                if (_disposed)
                {
                    return;
                }

                var clone = CurrentState.Clone();
                mutator(clone);

                if (clone.EqualsState(CurrentState))
                {
                    return;
                }

                CurrentState = clone;
                _savePending = true;
                _saveTimer.Change(SaveThrottleMilliseconds, Timeout.Infinite);
            }

            StateChanged?.Invoke(this, new PaneStateChangedEventArgs(changeKind, sourceWindowHandle));
        }

        private void FlushPendingSave()
        {
            PaneState pendingState = null;

            lock (_syncRoot)
            {
                if (_disposed || !_savePending)
                {
                    return;
                }

                pendingState = CurrentState.Clone();
                _savePending = false;
            }

            try
            {
                pendingState?.Save(_stateFilePath);
            }
            catch (Exception)
            {
            }
        }

        private static WorkbookMonitorMode NormalizeWorkbookMonitorMode(WorkbookMonitorMode workbookMonitorMode)
        {
            return Enum.IsDefined(typeof(WorkbookMonitorMode), workbookMonitorMode)
                ? workbookMonitorMode
                : WorkbookMonitorMode.All;
        }

        private static WorkbookSyncClosePolicy NormalizeWorkbookSyncClosePolicy(WorkbookSyncClosePolicy policy)
        {
            return Enum.IsDefined(typeof(WorkbookSyncClosePolicy), policy)
                ? policy
                : WorkbookSyncClosePolicy.BreakSync;
        }

        private static IEnumerable<WorkbookSyncGroup> NormalizeWorkbookSyncGroups(IReadOnlyList<WorkbookSyncGroup> groups)
        {
            var usedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var group in groups ?? Array.Empty<WorkbookSyncGroup>())
            {
                if (group == null ||
                    string.IsNullOrWhiteSpace(group.Key1) ||
                    string.IsNullOrWhiteSpace(group.Key2) ||
                    string.Equals(group.Key1, group.Key2, StringComparison.OrdinalIgnoreCase) ||
                    usedKeys.Contains(group.Key1) ||
                    usedKeys.Contains(group.Key2))
                {
                    continue;
                }

                usedKeys.Add(group.Key1);
                usedKeys.Add(group.Key2);
                yield return new WorkbookSyncGroup(group.Key1, group.Key2);
            }
        }
    }

    internal enum WorkbookMonitorMode
    {
        All = 0,
        GroupByMonitor = 1,
        CurrentMonitorOnly = 2
    }

    internal enum PanelPositionMode
    {
        Shared = 0,
        PerMonitor = 1
    }

    internal enum BookmarkThumbnailSize
    {
        None = 0,
        Small = 1,
        Medium = 2,
        Large = 3
    }

    internal static class NavigatorTabKeys
    {
        public const string Navigator = "navigator";
        public const string Search = "search";
        public const string Bookmarks = "bookmarks";
        public const string Workspaces = "workspaces";

        public static string Normalize(string key)
        {
            if (string.IsNullOrWhiteSpace(key))
            {
                return Navigator;
            }

            switch (key.Trim().ToLowerInvariant())
            {
                case Search:
                    return Search;
                case Bookmarks:
                    return Bookmarks;
                case Workspaces:
                    return Workspaces;
                default:
                    return Navigator;
            }
        }

        public static string FromLegacyIndex(int selectedTabIndex)
        {
            switch (selectedTabIndex)
            {
                case 1:
                    return Search;
                case 2:
                    return Bookmarks;
                default:
                    return Navigator;
            }
        }
    }

    internal enum PaneStateChangeKind
    {
        PaneVisibility,
        DockPosition,
        PaneWidth,
        ShowHiddenSheets,
        WorkbookPaneRatio,
        WorkbookOrder,
        WorkbookMonitorMode,
        WorkbookShortcutKeys,
        WorkbookSyncGroups,
        WorkbookSyncClosePolicy,
        SelectedTabKey,
        PanelPositionMode,
        MonitorDockPosition,
        PerMonitorVisibility,
        MonitorVisibility,
        ShowBookmarksTab,
        BookmarksShowCurrentWorkbookOnly,
        BookmarkThumbnailSize,
        BookmarkTrackCellPosition,
        ShowWorkspacesTab,
        ShowPerformanceMonitor,
        PerformanceMonitorIntervalSeconds,
        ShowCopyQaReference,
        ShowMinimap,
        MinimapWidth
    }

    internal sealed class PaneStateChangedEventArgs : EventArgs
    {
        public PaneStateChangedEventArgs(PaneStateChangeKind changeKind, int? sourceWindowHandle)
        {
            ChangeKind = changeKind;
            SourceWindowHandle = sourceWindowHandle;
        }

        public PaneStateChangeKind ChangeKind { get; }

        public int? SourceWindowHandle { get; }
    }

    internal sealed class PaneState
    {
        internal const int MinPaneWidth = 220;
        internal const double MinWorkbookPaneRatio = 0.15;
        internal const double MaxWorkbookPaneRatio = 0.85;
        internal const double RatioComparisonEpsilon = 0.0001;
        internal const string DefaultNextWorkbookKey = "%2";
        internal const string DefaultPrevWorkbookKey = "%1";
        internal const string DefaultLinkedWorkbookKey = "%`";
        internal const string DefaultGoToShortcutKey = "^g";
        internal const string DefaultSearchShortcutKey = "%f";
        internal const string DefaultFitShapeTextShortcutKey = "^%f";
        internal const string DefaultHubPanelShortcutKey = "%h";
        internal const string DefaultNavigatorTabShortcutKey = "%n";
        internal const string DefaultVisualBookmarkShortcutKey = "^+b";
        internal const string DefaultSelectedTabKey = NavigatorTabKeys.Navigator;
        internal const int DefaultPerformanceMonitorIntervalSeconds = 5;
        internal const int MinPerformanceMonitorIntervalSeconds = 1;
        internal const int MaxPerformanceMonitorIntervalSeconds = 60;
        internal const int DefaultMinimapWidth = 90;
        internal const int MinMinimapWidth = 56;
        internal const int MaxMinimapWidth = 200;
        private const string LegacyDefaultNextWorkbookKey = "%1";
        private const string LegacyDefaultPrevWorkbookKey = "%`";
        private const string LegacyDefaultLinkedWorkbookKey = "%2";

        public bool IsPaneVisible { get; set; }

        public bool ShowHiddenSheets { get; set; }

        public MsoCTPDockPosition DockPosition { get; set; } = MsoCTPDockPosition.msoCTPDockPositionLeft;

        public int PaneWidth { get; set; } = 320;

        public double WorkbookPaneRatio { get; set; } = 0.4;

        public string[] WorkbookOrder { get; set; } = Array.Empty<string>();

        public WorkbookMonitorMode WorkbookMonitorMode { get; set; } = XlHub.Services.WorkbookMonitorMode.GroupByMonitor;

        public string NextWorkbookKey { get; set; } = DefaultNextWorkbookKey;

        public string PrevWorkbookKey { get; set; } = DefaultPrevWorkbookKey;

        public string LinkedWorkbookKey { get; set; } = DefaultLinkedWorkbookKey;

        public string GoToShortcutKey { get; set; } = DefaultGoToShortcutKey;

        public string SearchShortcutKey { get; set; } = DefaultSearchShortcutKey;

        public string FitShapeTextShortcutKey { get; set; } = DefaultFitShapeTextShortcutKey;

        public string HubPanelShortcutKey { get; set; } = DefaultHubPanelShortcutKey;

        public string NavigatorTabShortcutKey { get; set; } = DefaultNavigatorTabShortcutKey;

        public string VisualBookmarkShortcutKey { get; set; } = DefaultVisualBookmarkShortcutKey;

        public WorkbookSyncGroup[] WorkbookSyncGroups { get; set; } = Array.Empty<WorkbookSyncGroup>();

        public WorkbookSyncClosePolicy WorkbookSyncClosePolicy { get; set; } = WorkbookSyncClosePolicy.BreakSync;

        public string SelectedTabKey { get; set; } = DefaultSelectedTabKey;

        public PanelPositionMode PanelPositionMode { get; set; } = PanelPositionMode.Shared;

        public Dictionary<string, MsoCTPDockPosition> MonitorDockPositions { get; set; }
            = new Dictionary<string, MsoCTPDockPosition>(StringComparer.OrdinalIgnoreCase);

        public bool PerMonitorVisibility { get; set; } = true;

        public Dictionary<string, bool> MonitorVisibility { get; set; }
            = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

        public bool ShowBookmarksTab { get; set; } = true;

        public bool BookmarksShowCurrentWorkbookOnly { get; set; }

        public BookmarkThumbnailSize BookmarkThumbnailSize { get; set; } = BookmarkThumbnailSize.Medium;

        public bool BookmarkTrackCellPosition { get; set; }

        public bool ShowWorkspacesTab { get; set; } = true;

        public bool ShowPerformanceMonitor { get; set; } = true;

        public int PerformanceMonitorIntervalSeconds { get; set; } = DefaultPerformanceMonitorIntervalSeconds;

        public bool ShowCopyQaReference { get; set; } = true;

        public bool ShowMinimap { get; set; } = true;

        public int MinimapWidth { get; set; } = DefaultMinimapWidth;

        public PaneState Clone()
        {
            return new PaneState
            {
                IsPaneVisible = IsPaneVisible,
                ShowHiddenSheets = ShowHiddenSheets,
                DockPosition = DockPosition,
                PaneWidth = PaneWidth,
                WorkbookPaneRatio = WorkbookPaneRatio,
                WorkbookOrder = WorkbookOrder?.ToArray() ?? Array.Empty<string>(),
                WorkbookMonitorMode = WorkbookMonitorMode,
                NextWorkbookKey = NextWorkbookKey,
                PrevWorkbookKey = PrevWorkbookKey,
                LinkedWorkbookKey = LinkedWorkbookKey,
                GoToShortcutKey = GoToShortcutKey,
                SearchShortcutKey = SearchShortcutKey,
                FitShapeTextShortcutKey = FitShapeTextShortcutKey,
                HubPanelShortcutKey = HubPanelShortcutKey,
                NavigatorTabShortcutKey = NavigatorTabShortcutKey,
                VisualBookmarkShortcutKey = VisualBookmarkShortcutKey,
                WorkbookSyncGroups = WorkbookSyncGroups?.ToArray() ?? Array.Empty<WorkbookSyncGroup>(),
                WorkbookSyncClosePolicy = WorkbookSyncClosePolicy,
                SelectedTabKey = SelectedTabKey,
                PanelPositionMode = PanelPositionMode,
                MonitorDockPositions = new Dictionary<string, MsoCTPDockPosition>(
                    MonitorDockPositions ?? new Dictionary<string, MsoCTPDockPosition>(),
                    StringComparer.OrdinalIgnoreCase),
                PerMonitorVisibility = PerMonitorVisibility,
                MonitorVisibility = new Dictionary<string, bool>(
                    MonitorVisibility ?? new Dictionary<string, bool>(),
                    StringComparer.OrdinalIgnoreCase),
                ShowBookmarksTab = ShowBookmarksTab,
                BookmarksShowCurrentWorkbookOnly = BookmarksShowCurrentWorkbookOnly,
                BookmarkThumbnailSize = BookmarkThumbnailSize,
                BookmarkTrackCellPosition = BookmarkTrackCellPosition,
                ShowWorkspacesTab = ShowWorkspacesTab,
                ShowPerformanceMonitor = ShowPerformanceMonitor,
                PerformanceMonitorIntervalSeconds = PerformanceMonitorIntervalSeconds,
                ShowCopyQaReference = ShowCopyQaReference,
                ShowMinimap = ShowMinimap,
                MinimapWidth = MinimapWidth
            };
        }

        public bool EqualsState(PaneState other)
        {
            return other != null &&
                   IsPaneVisible == other.IsPaneVisible &&
                   ShowHiddenSheets == other.ShowHiddenSheets &&
                   DockPosition == other.DockPosition &&
                   PaneWidth == other.PaneWidth &&
                   Math.Abs(WorkbookPaneRatio - other.WorkbookPaneRatio) < RatioComparisonEpsilon &&
                   WorkbookOrder.SequenceEqual(other.WorkbookOrder ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase) &&
                   WorkbookMonitorMode == other.WorkbookMonitorMode &&
                   string.Equals(NextWorkbookKey, other.NextWorkbookKey, StringComparison.Ordinal) &&
                   string.Equals(PrevWorkbookKey, other.PrevWorkbookKey, StringComparison.Ordinal) &&
                   string.Equals(LinkedWorkbookKey, other.LinkedWorkbookKey, StringComparison.Ordinal) &&
                   string.Equals(GoToShortcutKey, other.GoToShortcutKey, StringComparison.Ordinal) &&
                   string.Equals(SearchShortcutKey, other.SearchShortcutKey, StringComparison.Ordinal) &&
                   string.Equals(FitShapeTextShortcutKey, other.FitShapeTextShortcutKey, StringComparison.Ordinal) &&
                   string.Equals(HubPanelShortcutKey, other.HubPanelShortcutKey, StringComparison.Ordinal) &&
                   string.Equals(NavigatorTabShortcutKey, other.NavigatorTabShortcutKey, StringComparison.Ordinal) &&
                   string.Equals(VisualBookmarkShortcutKey, other.VisualBookmarkShortcutKey, StringComparison.Ordinal) &&
                   WorkbookSyncGroupsEqual(WorkbookSyncGroups, other.WorkbookSyncGroups) &&
                   WorkbookSyncClosePolicy == other.WorkbookSyncClosePolicy &&
                   string.Equals(SelectedTabKey, other.SelectedTabKey, StringComparison.OrdinalIgnoreCase) &&
                   PanelPositionMode == other.PanelPositionMode &&
                   MonitorDockPositionsEqual(MonitorDockPositions, other.MonitorDockPositions) &&
                   PerMonitorVisibility == other.PerMonitorVisibility &&
                   MonitorVisibilityEqual(MonitorVisibility, other.MonitorVisibility) &&
                   ShowBookmarksTab == other.ShowBookmarksTab &&
                   BookmarksShowCurrentWorkbookOnly == other.BookmarksShowCurrentWorkbookOnly &&
                   BookmarkThumbnailSize == other.BookmarkThumbnailSize &&
                   BookmarkTrackCellPosition == other.BookmarkTrackCellPosition &&
                   ShowWorkspacesTab == other.ShowWorkspacesTab &&
                   ShowPerformanceMonitor == other.ShowPerformanceMonitor &&
                   PerformanceMonitorIntervalSeconds == other.PerformanceMonitorIntervalSeconds &&
                   ShowCopyQaReference == other.ShowCopyQaReference &&
                   ShowMinimap == other.ShowMinimap &&
                   MinimapWidth == other.MinimapWidth;
        }

        public static PaneState Load(string path)
        {
            var state = new PaneState();

            if (!File.Exists(path))
            {
                return state;
            }

            foreach (var line in File.ReadAllLines(path, Encoding.UTF8))
            {
                if (string.IsNullOrWhiteSpace(line))
                {
                    continue;
                }

                var parts = line.Split(new[] { '=' }, 2);
                if (parts.Length != 2)
                {
                    continue;
                }

                var key = parts[0].Trim();
                var value = parts[1].Trim();

                if (key.Equals(nameof(IsPaneVisible), StringComparison.OrdinalIgnoreCase) &&
                    bool.TryParse(value, out var visible))
                {
                    state.IsPaneVisible = visible;
                }
                else if (key.Equals(nameof(ShowHiddenSheets), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var showHidden))
                {
                    state.ShowHiddenSheets = showHidden;
                }
                else if (key.Equals(nameof(DockPosition), StringComparison.OrdinalIgnoreCase) &&
                         Enum.TryParse(value, out MsoCTPDockPosition dockPosition))
                {
                    state.DockPosition = dockPosition;
                }
                else if (key.Equals(nameof(PaneWidth), StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var width))
                {
                    state.PaneWidth = Math.Max(MinPaneWidth, width);
                }
                else if (key.Equals(nameof(WorkbookPaneRatio), StringComparison.OrdinalIgnoreCase) &&
                         double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var ratio))
                {
                    state.WorkbookPaneRatio = Math.Max(MinWorkbookPaneRatio, Math.Min(MaxWorkbookPaneRatio, ratio));
                }
                else if (key.Equals(nameof(WorkbookOrder), StringComparison.OrdinalIgnoreCase))
                {
                    state.WorkbookOrder = value
                        .Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(Uri.UnescapeDataString)
                        .Where(item => !string.IsNullOrWhiteSpace(item))
                        .ToArray();
                }
                else if (key.Equals(nameof(WorkbookMonitorMode), StringComparison.OrdinalIgnoreCase) &&
                         Enum.TryParse(value, out WorkbookMonitorMode workbookMonitorMode) &&
                         Enum.IsDefined(typeof(WorkbookMonitorMode), workbookMonitorMode))
                {
                    state.WorkbookMonitorMode = workbookMonitorMode;
                }
                else if (key.Equals(nameof(NextWorkbookKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.NextWorkbookKey = value;
                }
                else if (key.Equals(nameof(PrevWorkbookKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.PrevWorkbookKey = value;
                }
                else if (key.Equals(nameof(LinkedWorkbookKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.LinkedWorkbookKey = value;
                }
                else if (key.Equals(nameof(GoToShortcutKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.GoToShortcutKey = value;
                }
                else if (key.Equals(nameof(SearchShortcutKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.SearchShortcutKey = value;
                }
                else if (key.Equals(nameof(FitShapeTextShortcutKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.FitShapeTextShortcutKey = value;
                }
                else if (key.Equals(nameof(HubPanelShortcutKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.HubPanelShortcutKey = value;
                }
                else if (key.Equals(nameof(NavigatorTabShortcutKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.NavigatorTabShortcutKey = value;
                }
                else if (key.Equals(nameof(VisualBookmarkShortcutKey), StringComparison.OrdinalIgnoreCase) &&
                         !string.IsNullOrWhiteSpace(value))
                {
                    state.VisualBookmarkShortcutKey = value;
                }
                else if (key.Equals(nameof(WorkbookSyncGroups), StringComparison.OrdinalIgnoreCase))
                {
                    state.WorkbookSyncGroups = value
                        .Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(pair =>
                        {
                            var groupParts = pair.Split(',');
                            return groupParts.Length == 2
                                ? new WorkbookSyncGroup(
                                    Uri.UnescapeDataString(groupParts[0]),
                                    Uri.UnescapeDataString(groupParts[1]))
                                : null;
                        })
                        .Where(group => group != null &&
                                        !string.IsNullOrWhiteSpace(group.Key1) &&
                                        !string.IsNullOrWhiteSpace(group.Key2))
                        .ToArray();
                }
                else if (key.Equals(nameof(WorkbookSyncClosePolicy), StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var syncClosePolicy) &&
                         Enum.IsDefined(typeof(WorkbookSyncClosePolicy), syncClosePolicy))
                {
                    state.WorkbookSyncClosePolicy = (WorkbookSyncClosePolicy)syncClosePolicy;
                }
                else if (key.Equals(nameof(SelectedTabKey), StringComparison.OrdinalIgnoreCase))
                {
                    state.SelectedTabKey = NavigatorTabKeys.Normalize(value);
                }
                else if (key.Equals("SelectedTabIndex", StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var selectedTabIndex))
                {
                    state.SelectedTabKey = NavigatorTabKeys.FromLegacyIndex(selectedTabIndex);
                }
                else if (key.Equals(nameof(PanelPositionMode), StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var posMode) &&
                         Enum.IsDefined(typeof(PanelPositionMode), posMode))
                {
                    state.PanelPositionMode = (PanelPositionMode)posMode;
                }
                else if (key.Equals(nameof(PerMonitorVisibility), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var perMonitorVisibility))
                {
                    state.PerMonitorVisibility = perMonitorVisibility;
                }
                else if (key.Equals(nameof(MonitorVisibility), StringComparison.OrdinalIgnoreCase))
                {
                    foreach (var entry in value.Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        var entryParts = entry.Split(new[] { ':' }, 2);
                        if (entryParts.Length == 2 &&
                            bool.TryParse(entryParts[1], out var monitorVis))
                        {
                            state.MonitorVisibility[Uri.UnescapeDataString(entryParts[0])] = monitorVis;
                        }
                    }
                }
                else if (key.Equals(nameof(ShowBookmarksTab), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var showBookmarksTab))
                {
                    state.ShowBookmarksTab = showBookmarksTab;
                }
                else if (key.Equals(nameof(BookmarksShowCurrentWorkbookOnly), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var bookmarksCurrentOnly))
                {
                    state.BookmarksShowCurrentWorkbookOnly = bookmarksCurrentOnly;
                }
                else if (key.Equals(nameof(BookmarkThumbnailSize), StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var thumbnailSize) &&
                         Enum.IsDefined(typeof(BookmarkThumbnailSize), thumbnailSize))
                {
                    state.BookmarkThumbnailSize = (BookmarkThumbnailSize)thumbnailSize;
                }
                else if (key.Equals(nameof(BookmarkTrackCellPosition), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var bookmarkTrackCellPosition))
                {
                    state.BookmarkTrackCellPosition = bookmarkTrackCellPosition;
                }
                else if (key.Equals(nameof(ShowWorkspacesTab), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var showWorkspacesTab))
                {
                    state.ShowWorkspacesTab = showWorkspacesTab;
                }
                else if (key.Equals(nameof(ShowPerformanceMonitor), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var showPerformanceMonitor))
                {
                    state.ShowPerformanceMonitor = showPerformanceMonitor;
                }
                else if (key.Equals(nameof(PerformanceMonitorIntervalSeconds), StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var performanceMonitorIntervalSeconds))
                {
                    state.PerformanceMonitorIntervalSeconds = ClampPerformanceMonitorIntervalSeconds(performanceMonitorIntervalSeconds);
                }
                else if (key.Equals(nameof(ShowCopyQaReference), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var showCopyQaReference))
                {
                    state.ShowCopyQaReference = showCopyQaReference;
                }
                else if (key.Equals(nameof(ShowMinimap), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var showMinimap))
                {
                    state.ShowMinimap = showMinimap;
                }
                else if (key.Equals(nameof(MinimapWidth), StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var minimapWidth))
                {
                    state.MinimapWidth = ClampMinimapWidth(minimapWidth);
                }
                else if (key.Equals(nameof(MonitorDockPositions), StringComparison.OrdinalIgnoreCase))
                {
                    foreach (var entry in value.Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        var entryParts = entry.Split(new[] { ':' }, 2);
                        if (entryParts.Length == 2 &&
                            int.TryParse(entryParts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out var posVal) &&
                            Enum.IsDefined(typeof(MsoCTPDockPosition), posVal))
                        {
                            state.MonitorDockPositions[Uri.UnescapeDataString(entryParts[0])] = (MsoCTPDockPosition)posVal;
                        }
                    }
                }
            }

            state.ApplyLegacyDefaultShortcutMigration();
            return state;
        }

        public void Save(string path)
        {
            var content = new StringBuilder()
                .AppendLine($"{nameof(IsPaneVisible)}={IsPaneVisible}")
                .AppendLine($"{nameof(ShowHiddenSheets)}={ShowHiddenSheets}")
                .AppendLine($"{nameof(DockPosition)}={DockPosition}")
                .AppendLine($"{nameof(PaneWidth)}={PaneWidth.ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(WorkbookPaneRatio)}={WorkbookPaneRatio.ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(WorkbookOrder)}={SerializeWorkbookOrder()}")
                .AppendLine($"{nameof(WorkbookMonitorMode)}={((int)WorkbookMonitorMode).ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(NextWorkbookKey)}={NextWorkbookKey}")
                .AppendLine($"{nameof(PrevWorkbookKey)}={PrevWorkbookKey}")
                .AppendLine($"{nameof(LinkedWorkbookKey)}={LinkedWorkbookKey}")
                .AppendLine($"{nameof(GoToShortcutKey)}={GoToShortcutKey}")
                .AppendLine($"{nameof(SearchShortcutKey)}={SearchShortcutKey}")
                .AppendLine($"{nameof(FitShapeTextShortcutKey)}={FitShapeTextShortcutKey}")
                .AppendLine($"{nameof(HubPanelShortcutKey)}={HubPanelShortcutKey}")
                .AppendLine($"{nameof(NavigatorTabShortcutKey)}={NavigatorTabShortcutKey}")
                .AppendLine($"{nameof(VisualBookmarkShortcutKey)}={VisualBookmarkShortcutKey}")
                .AppendLine($"{nameof(WorkbookSyncGroups)}={SerializeWorkbookSyncGroups()}")
                .AppendLine($"{nameof(WorkbookSyncClosePolicy)}={((int)WorkbookSyncClosePolicy).ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(SelectedTabKey)}={NavigatorTabKeys.Normalize(SelectedTabKey)}")
                .AppendLine($"{nameof(PanelPositionMode)}={((int)PanelPositionMode).ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(MonitorDockPositions)}={SerializeMonitorDockPositions()}")
                .AppendLine($"{nameof(PerMonitorVisibility)}={PerMonitorVisibility}")
                .AppendLine($"{nameof(MonitorVisibility)}={SerializeMonitorVisibility()}")
                .AppendLine($"{nameof(ShowBookmarksTab)}={ShowBookmarksTab}")
                .AppendLine($"{nameof(BookmarksShowCurrentWorkbookOnly)}={BookmarksShowCurrentWorkbookOnly}")
                .AppendLine($"{nameof(BookmarkThumbnailSize)}={((int)BookmarkThumbnailSize).ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(BookmarkTrackCellPosition)}={BookmarkTrackCellPosition}")
                .AppendLine($"{nameof(ShowWorkspacesTab)}={ShowWorkspacesTab}")
                .AppendLine($"{nameof(ShowPerformanceMonitor)}={ShowPerformanceMonitor}")
                .AppendLine($"{nameof(PerformanceMonitorIntervalSeconds)}={PerformanceMonitorIntervalSeconds.ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(ShowCopyQaReference)}={ShowCopyQaReference}")
                .AppendLine($"{nameof(ShowMinimap)}={ShowMinimap}")
                .AppendLine($"{nameof(MinimapWidth)}={MinimapWidth.ToString(CultureInfo.InvariantCulture)}")
                .ToString();

            File.WriteAllText(path, content, Encoding.UTF8);
        }

        internal static int ClampPerformanceMonitorIntervalSeconds(int seconds)
        {
            return Math.Max(
                MinPerformanceMonitorIntervalSeconds,
                Math.Min(MaxPerformanceMonitorIntervalSeconds, seconds));
        }

        internal static int ClampMinimapWidth(int width)
        {
            return Math.Max(MinMinimapWidth, Math.Min(MaxMinimapWidth, width));
        }

        private string SerializeMonitorDockPositions()
        {
            return string.Join(
                "|",
                (MonitorDockPositions ?? new Dictionary<string, MsoCTPDockPosition>())
                .Select(kv =>
                    Uri.EscapeDataString(kv.Key) + ":" +
                    ((int)kv.Value).ToString(CultureInfo.InvariantCulture)));
        }

        private string SerializeMonitorVisibility()
        {
            return string.Join(
                "|",
                (MonitorVisibility ?? new Dictionary<string, bool>())
                .Select(kv =>
                    Uri.EscapeDataString(kv.Key) + ":" + kv.Value));
        }

        private static bool MonitorVisibilityEqual(Dictionary<string, bool> left, Dictionary<string, bool> right)
        {
            var l = left ?? new Dictionary<string, bool>();
            var r = right ?? new Dictionary<string, bool>();
            if (l.Count != r.Count) return false;
            foreach (var kv in l)
            {
                if (!r.TryGetValue(kv.Key, out var v) || v != kv.Value) return false;
            }
            return true;
        }

        private string SerializeWorkbookOrder()
        {
            return string.Join(
                "|",
                (WorkbookOrder ?? Array.Empty<string>())
                .Where(item => !string.IsNullOrWhiteSpace(item))
                .Select(Uri.EscapeDataString));
        }

        private string SerializeWorkbookSyncGroups()
        {
            return string.Join(
                "|",
                (WorkbookSyncGroups ?? Array.Empty<WorkbookSyncGroup>())
                .Where(group => group != null &&
                                !string.IsNullOrWhiteSpace(group.Key1) &&
                                !string.IsNullOrWhiteSpace(group.Key2))
                .Select(group =>
                    Uri.EscapeDataString(group.Key1) + "," +
                    Uri.EscapeDataString(group.Key2)));
        }

        private static bool MonitorDockPositionsEqual(
            Dictionary<string, MsoCTPDockPosition> left,
            Dictionary<string, MsoCTPDockPosition> right)
        {
            var l = left ?? new Dictionary<string, MsoCTPDockPosition>();
            var r = right ?? new Dictionary<string, MsoCTPDockPosition>();
            if (l.Count != r.Count)
            {
                return false;
            }

            foreach (var kv in l)
            {
                if (!r.TryGetValue(kv.Key, out var v) || v != kv.Value)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool WorkbookSyncGroupsEqual(WorkbookSyncGroup[] left, WorkbookSyncGroup[] right)
        {
            var leftCount = left?.Length ?? 0;
            var rightCount = right?.Length ?? 0;
            if (leftCount != rightCount)
            {
                return false;
            }

            for (var index = 0; index < leftCount; index++)
            {
                if (!string.Equals(left[index]?.Key1, right[index]?.Key1, StringComparison.OrdinalIgnoreCase) ||
                    !string.Equals(left[index]?.Key2, right[index]?.Key2, StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }
            }

            return true;
        }

        private void ApplyLegacyDefaultShortcutMigration()
        {
            if (!string.Equals(NextWorkbookKey, LegacyDefaultNextWorkbookKey, StringComparison.Ordinal) ||
                !string.Equals(PrevWorkbookKey, LegacyDefaultPrevWorkbookKey, StringComparison.Ordinal) ||
                !string.Equals(LinkedWorkbookKey, LegacyDefaultLinkedWorkbookKey, StringComparison.Ordinal))
            {
                return;
            }

            NextWorkbookKey = DefaultNextWorkbookKey;
            PrevWorkbookKey = DefaultPrevWorkbookKey;
            LinkedWorkbookKey = DefaultLinkedWorkbookKey;
        }
    }

    internal sealed class WorkbookSyncGroup
    {
        public WorkbookSyncGroup(string key1, string key2)
        {
            Key1 = key1;
            Key2 = key2;
        }

        public string Key1 { get; }

        public string Key2 { get; }

        public bool Contains(string key) =>
            string.Equals(Key1, key, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(Key2, key, StringComparison.OrdinalIgnoreCase);

        public string GetPartnerKey(string key) =>
            string.Equals(Key1, key, StringComparison.OrdinalIgnoreCase)
                ? Key2
                : Key1;
    }

    internal enum WorkbookSyncClosePolicy
    {
        BreakSync = 0,
        CascadeClose = 1
    }
}

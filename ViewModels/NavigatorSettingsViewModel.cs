using System;
using System.Collections.ObjectModel;
using System.Linq;
using XlHub.Services;

namespace XlHub.ViewModels
{
    internal sealed class NavigatorSettingsSnapshot
    {
        public WorkbookMonitorMode WorkbookMonitorMode { get; set; }

        public BookmarkThumbnailSize BookmarkThumbnailSize { get; set; } = BookmarkThumbnailSize.Medium;

        public bool BookmarkTrackCellPosition { get; set; }

        public string NextWorkbookKey { get; set; }

        public string PrevWorkbookKey { get; set; }

        public string LinkedWorkbookKey { get; set; }

        public string GoToShortcutKey { get; set; }

        public string SearchShortcutKey { get; set; }

        public string FitShapeTextShortcutKey { get; set; }

        public string HubPanelShortcutKey { get; set; }

        public string NavigatorTabShortcutKey { get; set; }

        public string VisualBookmarkShortcutKey { get; set; }

        public WorkbookSyncClosePolicy WorkbookSyncClosePolicy { get; set; }

        public PanelPositionMode PanelPositionMode { get; set; }

        public bool PerMonitorVisibility { get; set; }

        public bool ShowPerformanceMonitor { get; set; }

        public bool ShowMinimap { get; set; }

        public int PerformanceMonitorIntervalSeconds { get; set; }

        public bool ShowBookmarksTab { get; set; }

        public bool ShowWorkspacesTab { get; set; }

        public bool ShowCopyQaReference { get; set; } = true;
    }

    internal sealed class NavigatorSettingsViewModel : BaseViewModel
    {
        internal const string ShortcutCapturePrompt = "Press a key...";

        private NavigatorSettingsSection _selectedSection;
        private ShortcutTarget? _activeShortcutTarget;
        private WorkbookMonitorMode _selectedMonitorMode;
        private BookmarkThumbnailSize _selectedBookmarkThumbnailSize;
        private bool _bookmarkTrackCellPosition;
        private WorkbookSyncClosePolicy _selectedSyncClosePolicy;
        private PanelPositionMode _selectedPanelPositionMode;
        private bool _perMonitorVisibility;
        private bool _showPerformanceMonitor;
        private bool _showMinimap;
        private int _performanceMonitorIntervalSeconds;
        private bool _showBookmarksTab;
        private bool _showWorkspacesTab;
        private bool _showCopyQaReference = true;
        private string _nextWorkbookKey;
        private string _prevWorkbookKey;
        private string _linkedWorkbookKey;
        private string _goToShortcutKey;
        private string _searchShortcutKey;
        private string _fitShapeTextShortcutKey;
        private string _hubPanelShortcutKey;
        private string _navigatorTabShortcutKey;
        private string _visualBookmarkShortcutKey;

        public NavigatorSettingsViewModel(NavigatorSettingsSnapshot snapshot)
        {
            snapshot = snapshot ?? new NavigatorSettingsSnapshot();

            Sections = new ObservableCollection<NavigatorSettingsSection>
            {
                new NavigatorSettingsSection(NavigatorSettingsSectionKeys.Tabs, "Tabs", "Visible tabs"),
                new NavigatorSettingsSection(NavigatorSettingsSectionKeys.Navigator, "Navigator", "Layout and workbooks"),
                new NavigatorSettingsSection(NavigatorSettingsSectionKeys.Bookmarks, "Bookmarks", "Thumbnail size"),
                new NavigatorSettingsSection(NavigatorSettingsSectionKeys.Panel, "Panel", "Pane position"),
                new NavigatorSettingsSection(NavigatorSettingsSectionKeys.Performance, "Performance", "Monitor display"),
                new NavigatorSettingsSection(NavigatorSettingsSectionKeys.Tools, "Tools", "Cell context menu"),
                new NavigatorSettingsSection(NavigatorSettingsSectionKeys.Keyboard, "Keyboard", "Shortcuts")
            };

            MonitorModeOptions = new ObservableCollection<NavigatorSettingsOption<WorkbookMonitorMode>>
            {
                new NavigatorSettingsOption<WorkbookMonitorMode>("All workbooks", WorkbookMonitorMode.All),
                new NavigatorSettingsOption<WorkbookMonitorMode>("Group by monitor", WorkbookMonitorMode.GroupByMonitor),
                new NavigatorSettingsOption<WorkbookMonitorMode>("This monitor only", WorkbookMonitorMode.CurrentMonitorOnly)
            };

            BookmarkThumbnailSizeOptions = new ObservableCollection<NavigatorSettingsOption<BookmarkThumbnailSize>>
            {
                new NavigatorSettingsOption<BookmarkThumbnailSize>("Hidden (text only)", BookmarkThumbnailSize.None),
                new NavigatorSettingsOption<BookmarkThumbnailSize>("Small", BookmarkThumbnailSize.Small),
                new NavigatorSettingsOption<BookmarkThumbnailSize>("Medium", BookmarkThumbnailSize.Medium),
                new NavigatorSettingsOption<BookmarkThumbnailSize>("Large", BookmarkThumbnailSize.Large)
            };

            SyncClosePolicyOptions = new ObservableCollection<NavigatorSettingsOption<WorkbookSyncClosePolicy>>
            {
                new NavigatorSettingsOption<WorkbookSyncClosePolicy>("Break the sync pair", WorkbookSyncClosePolicy.BreakSync),
                new NavigatorSettingsOption<WorkbookSyncClosePolicy>("Close the other workbook too", WorkbookSyncClosePolicy.CascadeClose)
            };

            PanelPositionModeOptions = new ObservableCollection<NavigatorSettingsOption<PanelPositionMode>>
            {
                new NavigatorSettingsOption<PanelPositionMode>("Same position for all monitors", PanelPositionMode.Shared),
                new NavigatorSettingsOption<PanelPositionMode>("Different position per monitor", PanelPositionMode.PerMonitor)
            };

            PerformanceMonitorIntervalOptions = new ObservableCollection<NavigatorSettingsOption<int>>
            {
                new NavigatorSettingsOption<int>("1s", 1),
                new NavigatorSettingsOption<int>("2s", 2),
                new NavigatorSettingsOption<int>("5s", 5),
                new NavigatorSettingsOption<int>("10s", 10),
                new NavigatorSettingsOption<int>("30s", 30),
                new NavigatorSettingsOption<int>("60s", 60)
            };

            ResetNextKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.Next, PaneState.DefaultNextWorkbookKey));
            ResetPrevKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.Previous, PaneState.DefaultPrevWorkbookKey));
            ResetLinkedKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.Linked, PaneState.DefaultLinkedWorkbookKey));
            ResetGoToKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.GoTo, PaneState.DefaultGoToShortcutKey));
            ResetSearchKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.Search, PaneState.DefaultSearchShortcutKey));
            ResetFitShapeTextKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.FitShapeText, PaneState.DefaultFitShapeTextShortcutKey));
            ResetHubPanelKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.HubPanel, PaneState.DefaultHubPanelShortcutKey));
            ResetNavigatorTabKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.NavigatorTab, PaneState.DefaultNavigatorTabShortcutKey));
            ResetVisualBookmarkKeyCommand = new RelayCommand(_ => SetShortcut(ShortcutTarget.VisualBookmark, PaneState.DefaultVisualBookmarkShortcutKey));

            SelectedSection = Sections.First();
            SelectedMonitorMode = snapshot.WorkbookMonitorMode;
            SelectedBookmarkThumbnailSize = snapshot.BookmarkThumbnailSize;
            BookmarkTrackCellPosition = snapshot.BookmarkTrackCellPosition;
            SelectedSyncClosePolicy = snapshot.WorkbookSyncClosePolicy;
            SelectedPanelPositionMode = snapshot.PanelPositionMode;
            PerMonitorVisibility = snapshot.PerMonitorVisibility;
            ShowPerformanceMonitor = snapshot.ShowPerformanceMonitor;
            ShowMinimap = snapshot.ShowMinimap;
            PerformanceMonitorIntervalSeconds = PaneState.ClampPerformanceMonitorIntervalSeconds(
                snapshot.PerformanceMonitorIntervalSeconds);
            ShowBookmarksTab = snapshot.ShowBookmarksTab;
            ShowWorkspacesTab = snapshot.ShowWorkspacesTab;
            ShowCopyQaReference = snapshot.ShowCopyQaReference;
            NextWorkbookKey = NormalizeShortcut(snapshot.NextWorkbookKey, PaneState.DefaultNextWorkbookKey);
            PrevWorkbookKey = NormalizeShortcut(snapshot.PrevWorkbookKey, PaneState.DefaultPrevWorkbookKey);
            LinkedWorkbookKey = NormalizeShortcut(snapshot.LinkedWorkbookKey, PaneState.DefaultLinkedWorkbookKey);
            GoToShortcutKey = NormalizeShortcut(snapshot.GoToShortcutKey, PaneState.DefaultGoToShortcutKey);
            SearchShortcutKey = NormalizeShortcut(snapshot.SearchShortcutKey, PaneState.DefaultSearchShortcutKey);
            FitShapeTextShortcutKey = NormalizeShortcut(snapshot.FitShapeTextShortcutKey, PaneState.DefaultFitShapeTextShortcutKey);
            HubPanelShortcutKey = NormalizeShortcut(snapshot.HubPanelShortcutKey, PaneState.DefaultHubPanelShortcutKey);
            NavigatorTabShortcutKey = NormalizeShortcut(snapshot.NavigatorTabShortcutKey, PaneState.DefaultNavigatorTabShortcutKey);
            VisualBookmarkShortcutKey = NormalizeShortcut(snapshot.VisualBookmarkShortcutKey, PaneState.DefaultVisualBookmarkShortcutKey);
        }

        public ObservableCollection<NavigatorSettingsSection> Sections { get; }

        public ObservableCollection<NavigatorSettingsOption<WorkbookMonitorMode>> MonitorModeOptions { get; }

        public ObservableCollection<NavigatorSettingsOption<BookmarkThumbnailSize>> BookmarkThumbnailSizeOptions { get; }

        public ObservableCollection<NavigatorSettingsOption<WorkbookSyncClosePolicy>> SyncClosePolicyOptions { get; }

        public ObservableCollection<NavigatorSettingsOption<PanelPositionMode>> PanelPositionModeOptions { get; }

        public ObservableCollection<NavigatorSettingsOption<int>> PerformanceMonitorIntervalOptions { get; }

        public RelayCommand ResetNextKeyCommand { get; }

        public RelayCommand ResetPrevKeyCommand { get; }

        public RelayCommand ResetLinkedKeyCommand { get; }

        public RelayCommand ResetGoToKeyCommand { get; }

        public RelayCommand ResetSearchKeyCommand { get; }

        public RelayCommand ResetFitShapeTextKeyCommand { get; }

        public RelayCommand ResetHubPanelKeyCommand { get; }

        public RelayCommand ResetNavigatorTabKeyCommand { get; }

        public RelayCommand ResetVisualBookmarkKeyCommand { get; }

        public NavigatorSettingsSection SelectedSection
        {
            get => _selectedSection;
            set
            {
                if (SetProperty(ref _selectedSection, value))
                {
                    OnPropertyChanged(nameof(SelectedSectionKey));
                }
            }
        }

        public string SelectedSectionKey => SelectedSection?.Key ?? NavigatorSettingsSectionKeys.Navigator;

        public WorkbookMonitorMode SelectedMonitorMode
        {
            get => _selectedMonitorMode;
            set => SetProperty(ref _selectedMonitorMode, value);
        }

        public BookmarkThumbnailSize SelectedBookmarkThumbnailSize
        {
            get => _selectedBookmarkThumbnailSize;
            set => SetProperty(ref _selectedBookmarkThumbnailSize, value);
        }

        public bool BookmarkTrackCellPosition
        {
            get => _bookmarkTrackCellPosition;
            set => SetProperty(ref _bookmarkTrackCellPosition, value);
        }

        public WorkbookSyncClosePolicy SelectedSyncClosePolicy
        {
            get => _selectedSyncClosePolicy;
            set => SetProperty(ref _selectedSyncClosePolicy, value);
        }

        public PanelPositionMode SelectedPanelPositionMode
        {
            get => _selectedPanelPositionMode;
            set => SetProperty(ref _selectedPanelPositionMode, value);
        }

        public bool PerMonitorVisibility
        {
            get => _perMonitorVisibility;
            set => SetProperty(ref _perMonitorVisibility, value);
        }

        public bool ShowPerformanceMonitor
        {
            get => _showPerformanceMonitor;
            set => SetProperty(ref _showPerformanceMonitor, value);
        }

        public bool ShowMinimap
        {
            get => _showMinimap;
            set => SetProperty(ref _showMinimap, value);
        }

        public int PerformanceMonitorIntervalSeconds
        {
            get => _performanceMonitorIntervalSeconds;
            set => SetProperty(
                ref _performanceMonitorIntervalSeconds,
                PaneState.ClampPerformanceMonitorIntervalSeconds(value));
        }

        public bool ShowBookmarksTab
        {
            get => _showBookmarksTab;
            set => SetProperty(ref _showBookmarksTab, value);
        }

        public bool ShowWorkspacesTab
        {
            get => _showWorkspacesTab;
            set => SetProperty(ref _showWorkspacesTab, value);
        }

        public bool ShowCopyQaReference
        {
            get => _showCopyQaReference;
            set => SetProperty(ref _showCopyQaReference, value);
        }

        public string NextWorkbookKey
        {
            get => _nextWorkbookKey;
            private set
            {
                if (SetProperty(ref _nextWorkbookKey, value))
                {
                    OnPropertyChanged(nameof(NextWorkbookKeyDisplay));
                }
            }
        }

        public string PrevWorkbookKey
        {
            get => _prevWorkbookKey;
            private set
            {
                if (SetProperty(ref _prevWorkbookKey, value))
                {
                    OnPropertyChanged(nameof(PrevWorkbookKeyDisplay));
                }
            }
        }

        public string LinkedWorkbookKey
        {
            get => _linkedWorkbookKey;
            private set
            {
                if (SetProperty(ref _linkedWorkbookKey, value))
                {
                    OnPropertyChanged(nameof(LinkedWorkbookKeyDisplay));
                }
            }
        }

        public string GoToShortcutKey
        {
            get => _goToShortcutKey;
            private set
            {
                if (SetProperty(ref _goToShortcutKey, value))
                {
                    OnPropertyChanged(nameof(GoToShortcutKeyDisplay));
                }
            }
        }

        public string SearchShortcutKey
        {
            get => _searchShortcutKey;
            private set
            {
                if (SetProperty(ref _searchShortcutKey, value))
                {
                    OnPropertyChanged(nameof(SearchShortcutKeyDisplay));
                }
            }
        }

        public string FitShapeTextShortcutKey
        {
            get => _fitShapeTextShortcutKey;
            private set
            {
                if (SetProperty(ref _fitShapeTextShortcutKey, value))
                {
                    OnPropertyChanged(nameof(FitShapeTextShortcutKeyDisplay));
                }
            }
        }

        public string HubPanelShortcutKey
        {
            get => _hubPanelShortcutKey;
            private set
            {
                if (SetProperty(ref _hubPanelShortcutKey, value))
                {
                    OnPropertyChanged(nameof(HubPanelShortcutKeyDisplay));
                }
            }
        }

        public string NavigatorTabShortcutKey
        {
            get => _navigatorTabShortcutKey;
            private set
            {
                if (SetProperty(ref _navigatorTabShortcutKey, value))
                {
                    OnPropertyChanged(nameof(NavigatorTabShortcutKeyDisplay));
                }
            }
        }

        public string VisualBookmarkShortcutKey
        {
            get => _visualBookmarkShortcutKey;
            private set
            {
                if (SetProperty(ref _visualBookmarkShortcutKey, value))
                {
                    OnPropertyChanged(nameof(VisualBookmarkShortcutKeyDisplay));
                }
            }
        }

        public string NextWorkbookKeyDisplay => GetShortcutDisplay(ShortcutTarget.Next, NextWorkbookKey);

        public string PrevWorkbookKeyDisplay => GetShortcutDisplay(ShortcutTarget.Previous, PrevWorkbookKey);

        public string LinkedWorkbookKeyDisplay => GetShortcutDisplay(ShortcutTarget.Linked, LinkedWorkbookKey);

        public string GoToShortcutKeyDisplay => GetShortcutDisplay(ShortcutTarget.GoTo, GoToShortcutKey);

        public string SearchShortcutKeyDisplay => GetShortcutDisplay(ShortcutTarget.Search, SearchShortcutKey);

        public string FitShapeTextShortcutKeyDisplay => GetShortcutDisplay(ShortcutTarget.FitShapeText, FitShapeTextShortcutKey);

        public string HubPanelShortcutKeyDisplay => GetShortcutDisplay(ShortcutTarget.HubPanel, HubPanelShortcutKey);

        public string NavigatorTabShortcutKeyDisplay => GetShortcutDisplay(ShortcutTarget.NavigatorTab, NavigatorTabShortcutKey);

        public string VisualBookmarkShortcutKeyDisplay => GetShortcutDisplay(ShortcutTarget.VisualBookmark, VisualBookmarkShortcutKey);

        public void BeginShortcutCapture(ShortcutTarget target)
        {
            SetActiveShortcutTarget(target);
        }

        public void EndShortcutCapture(ShortcutTarget target)
        {
            if (_activeShortcutTarget.HasValue &&
                _activeShortcutTarget.Value == target)
            {
                SetActiveShortcutTarget(null);
            }
        }

        public void SetShortcut(ShortcutTarget target, string shortcut)
        {
            if (string.IsNullOrWhiteSpace(shortcut))
            {
                return;
            }

            switch (target)
            {
                case ShortcutTarget.Next:
                    NextWorkbookKey = shortcut;
                    break;
                case ShortcutTarget.Previous:
                    PrevWorkbookKey = shortcut;
                    break;
                case ShortcutTarget.Linked:
                    LinkedWorkbookKey = shortcut;
                    break;
                case ShortcutTarget.GoTo:
                    GoToShortcutKey = shortcut;
                    break;
                case ShortcutTarget.Search:
                    SearchShortcutKey = shortcut;
                    break;
                case ShortcutTarget.FitShapeText:
                    FitShapeTextShortcutKey = shortcut;
                    break;
                case ShortcutTarget.HubPanel:
                    HubPanelShortcutKey = shortcut;
                    break;
                case ShortcutTarget.NavigatorTab:
                    NavigatorTabShortcutKey = shortcut;
                    break;
                case ShortcutTarget.VisualBookmark:
                    VisualBookmarkShortcutKey = shortcut;
                    break;
            }
        }

        private string GetShortcutDisplay(ShortcutTarget target, string shortcut)
        {
            return _activeShortcutTarget.HasValue &&
                   _activeShortcutTarget.Value == target
                ? ShortcutCapturePrompt
                : FormatKeyForDisplay(shortcut);
        }

        private void SetActiveShortcutTarget(ShortcutTarget? target)
        {
            if (_activeShortcutTarget == target)
            {
                return;
            }

            _activeShortcutTarget = target;
            NotifyShortcutDisplaysChanged();
        }

        private void NotifyShortcutDisplaysChanged()
        {
            OnPropertyChanged(nameof(NextWorkbookKeyDisplay));
            OnPropertyChanged(nameof(PrevWorkbookKeyDisplay));
            OnPropertyChanged(nameof(LinkedWorkbookKeyDisplay));
            OnPropertyChanged(nameof(GoToShortcutKeyDisplay));
            OnPropertyChanged(nameof(SearchShortcutKeyDisplay));
            OnPropertyChanged(nameof(FitShapeTextShortcutKeyDisplay));
            OnPropertyChanged(nameof(HubPanelShortcutKeyDisplay));
            OnPropertyChanged(nameof(NavigatorTabShortcutKeyDisplay));
            OnPropertyChanged(nameof(VisualBookmarkShortcutKeyDisplay));
        }

        public bool HasDuplicateShortcuts()
        {
            var shortcuts = new[]
            {
                NextWorkbookKey,
                PrevWorkbookKey,
                LinkedWorkbookKey,
                GoToShortcutKey,
                SearchShortcutKey,
                FitShapeTextShortcutKey,
                HubPanelShortcutKey,
                NavigatorTabShortcutKey,
                VisualBookmarkShortcutKey
            };

            for (var leftIndex = 0; leftIndex < shortcuts.Length; leftIndex++)
            {
                if (string.IsNullOrWhiteSpace(shortcuts[leftIndex]))
                {
                    continue;
                }

                for (var rightIndex = leftIndex + 1; rightIndex < shortcuts.Length; rightIndex++)
                {
                    if (string.Equals(shortcuts[leftIndex], shortcuts[rightIndex], StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        public void SelectKeyboardSection()
        {
            SelectedSection = Sections.FirstOrDefault(section =>
                string.Equals(section.Key, NavigatorSettingsSectionKeys.Keyboard, StringComparison.OrdinalIgnoreCase));
        }

        public NavigatorSettingsSnapshot CreateSnapshot()
        {
            return new NavigatorSettingsSnapshot
            {
                WorkbookMonitorMode = SelectedMonitorMode,
                BookmarkThumbnailSize = SelectedBookmarkThumbnailSize,
                BookmarkTrackCellPosition = BookmarkTrackCellPosition,
                NextWorkbookKey = NextWorkbookKey,
                PrevWorkbookKey = PrevWorkbookKey,
                LinkedWorkbookKey = LinkedWorkbookKey,
                GoToShortcutKey = GoToShortcutKey,
                SearchShortcutKey = SearchShortcutKey,
                FitShapeTextShortcutKey = FitShapeTextShortcutKey,
                HubPanelShortcutKey = HubPanelShortcutKey,
                NavigatorTabShortcutKey = NavigatorTabShortcutKey,
                VisualBookmarkShortcutKey = VisualBookmarkShortcutKey,
                WorkbookSyncClosePolicy = SelectedSyncClosePolicy,
                PanelPositionMode = SelectedPanelPositionMode,
                PerMonitorVisibility = PerMonitorVisibility,
                ShowPerformanceMonitor = ShowPerformanceMonitor,
                ShowMinimap = ShowMinimap,
                PerformanceMonitorIntervalSeconds = PerformanceMonitorIntervalSeconds,
                ShowBookmarksTab = ShowBookmarksTab,
                ShowWorkspacesTab = ShowWorkspacesTab,
                ShowCopyQaReference = ShowCopyQaReference
            };
        }

        internal static string FormatKeyForDisplay(string onKey)
        {
            if (string.IsNullOrEmpty(onKey))
            {
                return string.Empty;
            }

            var parts = new System.Collections.Generic.List<string>();
            var index = 0;
            while (index < onKey.Length &&
                   (onKey[index] == '%' || onKey[index] == '^' || onKey[index] == '+'))
            {
                switch (onKey[index])
                {
                    case '%':
                        parts.Add("Alt");
                        break;
                    case '^':
                        parts.Add("Ctrl");
                        break;
                    case '+':
                        parts.Add("Shift");
                        break;
                }

                index++;
            }

            if (index >= onKey.Length)
            {
                return string.Join(" + ", parts);
            }

            var remainder = onKey.Substring(index);
            if (remainder.StartsWith("{", StringComparison.Ordinal) &&
                remainder.EndsWith("}", StringComparison.Ordinal))
            {
                parts.Add(remainder.Substring(1, remainder.Length - 2));
            }
            else
            {
                parts.Add(remainder.ToUpperInvariant());
            }

            return string.Join(" + ", parts);
        }

        private static string NormalizeShortcut(string shortcut, string fallback)
        {
            return string.IsNullOrWhiteSpace(shortcut)
                ? fallback
                : shortcut;
        }
    }

    internal sealed class NavigatorSettingsSection
    {
        public NavigatorSettingsSection(string key, string title, string description)
        {
            Key = key;
            Title = title;
            Description = description;
        }

        public string Key { get; }

        public string Title { get; }

        public string Description { get; }
    }

    internal sealed class NavigatorSettingsOption<T>
    {
        public NavigatorSettingsOption(string label, T value)
        {
            Label = label;
            Value = value;
        }

        public string Label { get; }

        public T Value { get; }
    }

    internal enum ShortcutTarget
    {
        Next,
        Previous,
        Linked,
        GoTo,
        Search,
        FitShapeText,
        HubPanel,
        NavigatorTab,
        VisualBookmark
    }

    internal static class NavigatorSettingsSectionKeys
    {
        public const string Navigator = "Navigator";
        public const string Bookmarks = "Bookmarks";
        public const string Panel = "Panel";
        public const string Performance = "Performance";
        public const string Tabs = "Tabs";
        public const string Tools = "Tools";
        public const string Keyboard = "Keyboard";
    }
}

using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Data;
using System.Windows.Threading;
using XlHub.Models;
using XlHub.Services;

namespace XlHub.ViewModels
{
    internal sealed class VisualBookmarksViewModel : BaseViewModel, IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly VisualBookmarkStoreService _store;
        private readonly PaneStateService _paneStateService;
        private readonly Dispatcher _dispatcher;

        private VisualBookmarkItem _selectedBookmark;
        private VisualBookmarkItem _pendingBookmark;
        private string _pendingTargetPath;
        private VisualBookmarkItem _dragSourceBookmark;
        private VisualBookmarkItem _dropTargetBookmark;
        private string _activeWorkbookKey;
        private bool _disposed;

        public VisualBookmarksViewModel(
            ExcelInteropService excelService,
            VisualBookmarkStoreService store,
            PaneStateService paneStateService)
        {
            _excelService = excelService ?? throw new ArgumentNullException(nameof(excelService));
            _store = store ?? throw new ArgumentNullException(nameof(store));
            _paneStateService = paneStateService ?? throw new ArgumentNullException(nameof(paneStateService));
            _dispatcher = Dispatcher.CurrentDispatcher;

            Bookmarks = new ObservableCollection<VisualBookmarkItem>();
            BookmarksView = CollectionViewSource.GetDefaultView(Bookmarks);
            BookmarksView.Filter = FilterBookmark;

            CaptureBookmarkCommand = new RelayCommand(_ => CaptureBookmark());
            GoToBookmarkCommand = new RelayCommand(
                parameter => GoToBookmark(ResolveTarget(parameter)),
                parameter => ResolveTarget(parameter) != null);
            DeleteBookmarkCommand = new RelayCommand(
                parameter => DeleteBookmark(ResolveTarget(parameter)),
                parameter => ResolveTarget(parameter) != null);

            _activeWorkbookKey = _excelService.GetActiveWorkbookKey();
            _excelService.WorkbookCatalogChanged += OnWorkbookCatalogChanged;
            _excelService.ActiveWindowChanged += OnActiveWindowChanged;
            _store.StoreChanged += OnStoreChanged;
            _paneStateService.StateChanged += OnPaneStateChanged;

            ReloadBookmarks();
        }

        public ObservableCollection<VisualBookmarkItem> Bookmarks { get; }

        public ICollectionView BookmarksView { get; }

        public RelayCommand CaptureBookmarkCommand { get; }

        public RelayCommand GoToBookmarkCommand { get; }

        public RelayCommand DeleteBookmarkCommand { get; }

        public bool HasVisibleBookmarks => BookmarksView != null && !BookmarksView.IsEmpty;

        public bool HasSelectedBookmark => SelectedBookmark != null;

        public bool ShowThumbnail =>
            _paneStateService.CurrentState.BookmarkThumbnailSize != BookmarkThumbnailSize.None;

        public double ThumbnailWidth
        {
            get
            {
                switch (_paneStateService.CurrentState.BookmarkThumbnailSize)
                {
                    case BookmarkThumbnailSize.Small:
                        return 48;
                    case BookmarkThumbnailSize.Large:
                        return 120;
                    default:
                        return 72;
                }
            }
        }

        public double ThumbnailHeight
        {
            get
            {
                switch (_paneStateService.CurrentState.BookmarkThumbnailSize)
                {
                    case BookmarkThumbnailSize.Small:
                        return 32;
                    case BookmarkThumbnailSize.Large:
                        return 80;
                    default:
                        return 48;
                }
            }
        }

        public string CaptureButtonText =>
            string.Format(CultureInfo.CurrentCulture, "Capture ({0})", ShortcutDisplay);

        public string EmptyStateText =>
            ShowCurrentWorkbookOnly && Bookmarks.Count > 0
                ? "No bookmarks for the current workbook."
                : string.Format(
                    CultureInfo.CurrentCulture,
                    "No bookmarks yet.\nPress {0} in Excel to pin the current cell.",
                    ShortcutDisplay);

        public bool ShowCurrentWorkbookOnly
        {
            get => _paneStateService.CurrentState.BookmarksShowCurrentWorkbookOnly;
            set
            {
                if (value == ShowCurrentWorkbookOnly)
                {
                    return;
                }

                _paneStateService.UpdateBookmarksShowCurrentWorkbookOnly(value);
            }
        }

        public VisualBookmarkItem SelectedBookmark
        {
            get => _selectedBookmark;
            set
            {
                if (SetProperty(ref _selectedBookmark, value))
                {
                    OnPropertyChanged(nameof(HasSelectedBookmark));
                    OnPropertyChanged(nameof(SelectedBookmarkTitle));
                    RaiseCommandStates();
                }
            }
        }

        public string SelectedBookmarkTitle
        {
            get => SelectedBookmark?.Title ?? string.Empty;
            set
            {
                var bookmark = SelectedBookmark;
                if (bookmark == null)
                {
                    return;
                }

                var newValue = value ?? string.Empty;
                if (string.Equals(bookmark.Title, newValue, StringComparison.Ordinal))
                {
                    return;
                }

                bookmark.Title = newValue;
                OnPropertyChanged();
                _store.Rename(bookmark.Id, newValue);
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _excelService.WorkbookCatalogChanged -= OnWorkbookCatalogChanged;
            _excelService.ActiveWindowChanged -= OnActiveWindowChanged;
            _store.StoreChanged -= OnStoreChanged;
            _paneStateService.StateChanged -= OnPaneStateChanged;
        }

        public void BeginBookmarkDrag(VisualBookmarkItem bookmark)
        {
            ClearBookmarkDragState();
            if (bookmark == null)
            {
                return;
            }

            _dragSourceBookmark = bookmark;
            bookmark.IsDragSource = true;
        }

        public bool CanMoveBookmark(VisualBookmarkItem source, VisualBookmarkItem target)
        {
            return source != null &&
                   target != null &&
                   !ReferenceEquals(source, target);
        }

        public void UpdateBookmarkDropTarget(VisualBookmarkItem target, bool insertAfterTarget)
        {
            if (_dropTargetBookmark != null)
            {
                _dropTargetBookmark.IsDropInsertBefore = false;
                _dropTargetBookmark.IsDropInsertAfter = false;
            }

            _dropTargetBookmark = target;

            if (target == null || ReferenceEquals(target, _dragSourceBookmark))
            {
                return;
            }

            target.IsDropInsertBefore = !insertAfterTarget;
            target.IsDropInsertAfter = insertAfterTarget;
        }

        public void ClearBookmarkDragState()
        {
            if (_dragSourceBookmark != null)
            {
                _dragSourceBookmark.IsDragSource = false;
                _dragSourceBookmark = null;
            }

            if (_dropTargetBookmark != null)
            {
                _dropTargetBookmark.IsDropInsertBefore = false;
                _dropTargetBookmark.IsDropInsertAfter = false;
                _dropTargetBookmark = null;
            }
        }

        public void MoveBookmark(VisualBookmarkItem source, VisualBookmarkItem target, bool insertAfterTarget)
        {
            // Reordering is computed against the full Bookmarks collection. While the list is filtered
            // to the current workbook, the visible neighbours are not adjacent in the underlying list,
            // so a move would silently shift unrelated workbooks' bookmarks. Disable reorder when filtered.
            if (ShowCurrentWorkbookOnly || !CanMoveBookmark(source, target))
            {
                ClearBookmarkDragState();
                return;
            }

            RunOnDispatcher(() =>
            {
                var oldIndex = Bookmarks.IndexOf(source);
                var targetIndex = Bookmarks.IndexOf(target);
                if (oldIndex < 0 || targetIndex < 0)
                {
                    ClearBookmarkDragState();
                    return;
                }

                var insertIndex = insertAfterTarget ? targetIndex + 1 : targetIndex;
                if (oldIndex < insertIndex)
                {
                    insertIndex--;
                }

                if (insertIndex >= 0 && insertIndex < Bookmarks.Count && oldIndex != insertIndex)
                {
                    Bookmarks.Move(oldIndex, insertIndex);
                    _store.Reorder(Bookmarks.Select(b => b.Id).ToList());
                }

                ClearBookmarkDragState();
            });
        }

        private string ShortcutDisplay =>
            NavigatorSettingsViewModel.FormatKeyForDisplay(
                _paneStateService.CurrentState.VisualBookmarkShortcutKey
                ?? PaneState.DefaultVisualBookmarkShortcutKey);

        private bool FilterBookmark(object item)
        {
            if (!ShowCurrentWorkbookOnly)
            {
                return true;
            }

            return item is VisualBookmarkItem bookmark &&
                   ExcelWorkbookIdentity.EqualsKey(bookmark.WorkbookKey, _activeWorkbookKey);
        }

        private VisualBookmarkItem ResolveTarget(object parameter)
        {
            return parameter as VisualBookmarkItem ?? SelectedBookmark;
        }

        private void OnStoreChanged(object sender, EventArgs e)
        {
            RunOnDispatcher(() =>
            {
                if (_disposed)
                {
                    return;
                }

                ReloadBookmarks();
            });
        }

        private void OnActiveWindowChanged(object sender, EventArgs e)
        {
            RunOnDispatcher(() =>
            {
                if (_disposed)
                {
                    return;
                }

                _activeWorkbookKey = _excelService.GetActiveWorkbookKey();
                if (ShowCurrentWorkbookOnly)
                {
                    RefreshView();
                }
            });
        }

        private void OnPaneStateChanged(object sender, PaneStateChangedEventArgs e)
        {
            RunOnDispatcher(() =>
            {
                if (_disposed)
                {
                    return;
                }

                if (e.ChangeKind == PaneStateChangeKind.BookmarksShowCurrentWorkbookOnly)
                {
                    OnPropertyChanged(nameof(ShowCurrentWorkbookOnly));
                    RefreshView();
                }
                else if (e.ChangeKind == PaneStateChangeKind.WorkbookShortcutKeys)
                {
                    OnPropertyChanged(nameof(CaptureButtonText));
                    OnPropertyChanged(nameof(EmptyStateText));
                }
                else if (e.ChangeKind == PaneStateChangeKind.BookmarkThumbnailSize)
                {
                    OnPropertyChanged(nameof(ShowThumbnail));
                    OnPropertyChanged(nameof(ThumbnailWidth));
                    OnPropertyChanged(nameof(ThumbnailHeight));
                }
            });
        }

        private void OnWorkbookCatalogChanged(object sender, EventArgs e)
        {
            RunOnDispatcher(() =>
            {
                if (_disposed ||
                    _pendingBookmark == null ||
                    string.IsNullOrWhiteSpace(_pendingTargetPath))
                {
                    return;
                }

                var openKey = FindOpenWorkbookKeyByPath(_pendingTargetPath);
                if (openKey == null)
                {
                    return;
                }

                var bookmark = _pendingBookmark;
                _pendingBookmark = null;
                _pendingTargetPath = null;
                NavigateToBookmark(bookmark, openKey);
            });
        }

        private void CaptureBookmark()
        {
            if (_disposed)
            {
                return;
            }

            _excelService.CaptureVisualBookmarkFromShortcut();
        }

        private void GoToBookmark(VisualBookmarkItem bookmark)
        {
            if (bookmark == null)
            {
                return;
            }

            var openKey = ResolveOpenWorkbookKey(bookmark);
            if (openKey != null)
            {
                NavigateToBookmark(bookmark, openKey);
                return;
            }

            TryReopenForBookmark(bookmark);
        }

        private void NavigateToBookmark(VisualBookmarkItem bookmark, string workbookKey)
        {
            _excelService.ActivateBookmarkCell(
                workbookKey,
                bookmark.SheetName,
                bookmark.CellAddress,
                bookmark.NamedRangeName,
                completion => RunOnDispatcher(() =>
                {
                    if (_disposed || completion == null || !completion.IsSuccess)
                    {
                        return;
                    }

                    var resolvedSheet = completion.SheetName;
                    var resolvedCell = completion.CellAddress;
                    if (string.IsNullOrWhiteSpace(resolvedSheet) || string.IsNullOrWhiteSpace(resolvedCell))
                    {
                        return;
                    }

                    if (string.Equals(bookmark.SheetName, resolvedSheet, StringComparison.Ordinal) &&
                        string.Equals(bookmark.CellAddress, resolvedCell, StringComparison.Ordinal))
                    {
                        return;
                    }

                    // Named range followed an insert/delete — persist the shifted location.
                    bookmark.SheetName = resolvedSheet;
                    bookmark.CellAddress = resolvedCell;
                    _store.UpdateLocation(bookmark.Id, resolvedSheet, resolvedCell);
                }));
        }

        private void TryReopenForBookmark(VisualBookmarkItem bookmark)
        {
            var targetPath = bookmark.WorkbookFullPath;
            if (!string.IsNullOrWhiteSpace(targetPath))
            {
                TryFindNewestFamilyFileOnDisk(bookmark.WorkbookFullPath, out targetPath);
            }

            if (string.IsNullOrWhiteSpace(targetPath) || !File.Exists(targetPath))
            {
                MessageBox.Show(
                    "This workbook is closed and its file could not be found.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            var prompt = string.Format(
                CultureInfo.CurrentCulture,
                "The workbook for this bookmark is not open.\r\n\r\nOpen it now?\r\n{0}",
                targetPath);
            var answer = MessageBox.Show(
                prompt,
                "XL Hub",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);
            if (answer != MessageBoxResult.Yes)
            {
                return;
            }

            _pendingBookmark = bookmark;
            _pendingTargetPath = targetPath;
            _excelService.OpenWorkbookByPath(targetPath);
        }

        private void DeleteBookmark(VisualBookmarkItem bookmark)
        {
            if (bookmark == null)
            {
                return;
            }

            if (!string.IsNullOrWhiteSpace(bookmark.NamedRangeName))
            {
                _excelService.DeleteBookmarkNamedRange(bookmark.WorkbookKey, bookmark.NamedRangeName);
            }

            _store.Delete(bookmark.Id);
        }

        // Resolves which OPEN workbook a bookmark should navigate into:
        // exact match first, otherwise the newest open workbook in the same version family.
        private string ResolveOpenWorkbookKey(VisualBookmarkItem bookmark)
        {
            var workbooks = _excelService.GetAllWorkbooks();
            if (workbooks == null || workbooks.Count == 0)
            {
                return null;
            }

            var exact = workbooks.FirstOrDefault(w => ExcelWorkbookIdentity.EqualsKey(w.Key, bookmark.WorkbookKey));
            if (exact != null)
            {
                return exact.Key;
            }

            if (string.IsNullOrWhiteSpace(bookmark.WorkbookFullPath) ||
                !WorkbookVersionFamilyResolver.TryParseFile(bookmark.WorkbookFullPath, out var bookmarkInfo))
            {
                return null;
            }

            WorkbookItem bestItem = null;
            WorkbookVersionFileInfo bestInfo = null;
            foreach (var workbook in workbooks)
            {
                if (string.IsNullOrWhiteSpace(workbook.FullPath) ||
                    !WorkbookVersionFamilyResolver.TryParseFile(workbook.FullPath, out var info) ||
                    !string.Equals(info.FamilyKey, bookmarkInfo.FamilyKey, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (bestInfo == null ||
                    (WorkbookVersionFamilyResolver.TryCompareVersions(bestInfo, info, out var comparison) && comparison < 0))
                {
                    bestItem = workbook;
                    bestInfo = info;
                }
            }

            return bestItem?.Key;
        }

        // Finds the newest version file on disk in the same family; falls back to the stored path.
        private bool TryFindNewestFamilyFileOnDisk(string fullPath, out string newestPath)
        {
            newestPath = fullPath;
            if (string.IsNullOrWhiteSpace(fullPath) ||
                !WorkbookVersionFamilyResolver.TryParseFile(fullPath, out var info))
            {
                return !string.IsNullOrWhiteSpace(fullPath);
            }

            var newestInfo = info;
            try
            {
                foreach (var filePath in Directory.EnumerateFiles(
                    info.DirectoryPath,
                    "*" + info.Extension,
                    SearchOption.TopDirectoryOnly))
                {
                    if (!WorkbookVersionFamilyResolver.TryParseFile(filePath, out var candidate) ||
                        !string.Equals(candidate.FamilyKey, info.FamilyKey, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    if (WorkbookVersionFamilyResolver.TryCompareVersions(newestInfo, candidate, out var comparison) &&
                        comparison < 0)
                    {
                        newestInfo = candidate;
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryFindNewestFamilyFileOnDisk), exception);
            }

            newestPath = newestInfo.FullPath;
            return true;
        }

        private string FindOpenWorkbookKeyByPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return null;
            }

            var expectedKey = ExcelWorkbookIdentity.BuildKey(null, path);
            var workbooks = _excelService.GetAllWorkbooks();
            var match = workbooks?.FirstOrDefault(w => ExcelWorkbookIdentity.EqualsKey(w.Key, expectedKey));
            return match?.Key;
        }

        private void ReloadBookmarks()
        {
            // Re-read the active workbook so the "current workbook only" filter is never applied with a
            // stale key (StoreChanged and ActiveWindowChanged have no ordering guarantee).
            _activeWorkbookKey = _excelService.GetActiveWorkbookKey();

            var selectedId = SelectedBookmark?.Id;

            Bookmarks.Clear();
            foreach (var entry in _store.LoadAll())
            {
                Bookmarks.Add(CreateItem(entry));
            }

            if (!string.IsNullOrEmpty(selectedId))
            {
                SelectedBookmark = Bookmarks.FirstOrDefault(b =>
                    string.Equals(b.Id, selectedId, StringComparison.OrdinalIgnoreCase));
            }

            RefreshView();
            RaiseCommandStates();
        }

        private void RefreshView()
        {
            BookmarksView?.Refresh();
            OnPropertyChanged(nameof(HasVisibleBookmarks));
            OnPropertyChanged(nameof(EmptyStateText));
        }

        private VisualBookmarkItem CreateItem(VisualBookmarkEntry entry)
        {
            return new VisualBookmarkItem
            {
                Id = entry.Id,
                Title = entry.Title,
                WorkbookKey = entry.WorkbookKey,
                WorkbookName = entry.WorkbookName,
                WorkbookFullPath = entry.WorkbookFullPath,
                SheetName = entry.SheetName,
                CellAddress = entry.CellAddress,
                NamedRangeName = entry.NamedRangeName,
                ThumbnailFilePath = _store.GetThumbnailPath(entry.ThumbnailFileName)
            };
        }

        private void RaiseCommandStates()
        {
            GoToBookmarkCommand.RaiseCanExecuteChanged();
            DeleteBookmarkCommand.RaiseCanExecuteChanged();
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

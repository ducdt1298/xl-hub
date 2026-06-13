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
        private VisualBookmarkItem _pendingReopenBookmark;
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
            if (!CanMoveBookmark(source, target))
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
            RunOnDispatcher(ReloadBookmarks);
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
                if (_disposed || _pendingReopenBookmark == null)
                {
                    return;
                }

                if (!IsWorkbookOpen(_pendingReopenBookmark.WorkbookKey))
                {
                    return;
                }

                var bookmark = _pendingReopenBookmark;
                _pendingReopenBookmark = null;
                NavigateToBookmark(bookmark);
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

            if (!IsWorkbookOpen(bookmark.WorkbookKey))
            {
                TryReopenWorkbook(bookmark);
                return;
            }

            NavigateToBookmark(bookmark);
        }

        private void NavigateToBookmark(VisualBookmarkItem bookmark)
        {
            _excelService.ActivateCell(
                bookmark.WorkbookKey,
                bookmark.SheetName,
                bookmark.CellAddress);
        }

        private void TryReopenWorkbook(VisualBookmarkItem bookmark)
        {
            if (string.IsNullOrWhiteSpace(bookmark.WorkbookFullPath) ||
                !File.Exists(bookmark.WorkbookFullPath))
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
                bookmark.WorkbookFullPath);
            var answer = MessageBox.Show(
                prompt,
                "XL Hub",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);
            if (answer != MessageBoxResult.Yes)
            {
                return;
            }

            _pendingReopenBookmark = bookmark;
            _excelService.OpenWorkbookByPath(bookmark.WorkbookFullPath);
        }

        private void DeleteBookmark(VisualBookmarkItem bookmark)
        {
            if (bookmark == null)
            {
                return;
            }

            _store.Delete(bookmark.Id);
        }

        private bool IsWorkbookOpen(string workbookKey)
        {
            if (string.IsNullOrWhiteSpace(workbookKey))
            {
                return false;
            }

            var workbooks = _excelService.GetAllWorkbooks();
            return workbooks != null &&
                   workbooks.Any(w => ExcelWorkbookIdentity.EqualsKey(w.Key, workbookKey));
        }

        private void ReloadBookmarks()
        {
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

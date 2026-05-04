using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Data;
using System.Windows.Threading;
using Microsoft.Win32;
using XlHub.Models;
using XlHub.Services;

namespace XlHub.ViewModels
{
    internal sealed class NotesViewModel : BaseViewModel, IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly WorkbookNotesStoreService _notesStoreService;
        private readonly Dispatcher _dispatcher;
        private readonly DispatcherTimer _saveDebounceTimer;
        private readonly DispatcherTimer _locationRefreshDebounceTimer;

        private WorkbookNoteItem _selectedNote;
        private string _searchText = string.Empty;
        private string _currentWorkbookKey;
        private string _currentNotesGroupKey;
        private string _currentWorkbookName;
        private string _currentWorkbookFullPath;
        private string _statusText = string.Empty;
        private bool _hasVisibleNotes;
        private bool _hasPendingSave;
        private bool _isChangingSelectedNote;
        private bool _isInternalNoteMutation;
        private bool _disposed;

        public NotesViewModel(
            ExcelInteropService excelService,
            WorkbookNotesStoreService notesStoreService)
        {
            _excelService = excelService ?? throw new ArgumentNullException(nameof(excelService));
            _notesStoreService = notesStoreService ?? throw new ArgumentNullException(nameof(notesStoreService));
            _dispatcher = Dispatcher.CurrentDispatcher;

            Notes = new RangeObservableCollection<WorkbookNoteItem>();
            VisibleNotes = CollectionViewSource.GetDefaultView(Notes);
            if (VisibleNotes != null)
            {
                VisibleNotes.Filter = FilterVisibleNote;
            }

            NewNoteCommand = new RelayCommand(_ => CreateNote(), _ => CanCreateNote);
            DeleteSelectedNoteCommand = new RelayCommand(
                _ => DeleteSelectedNote(),
                _ => CanDeleteSelectedNote);
            GoToSelectedNoteCommand = new RelayCommand(
                _ => GoToSelectedNote(),
                _ => CanGoToSelectedNote);
            ExportNotesCommand = new RelayCommand(
                _ => ExportNotes(),
                _ => CanExportNotes);
            ImportNotesCommand = new RelayCommand(
                _ => ImportNotes(),
                _ => CanImportNotes);

            _saveDebounceTimer = new DispatcherTimer(
                TimeSpan.FromMilliseconds(250),
                DispatcherPriority.Background,
                OnSaveDebounceTick,
                _dispatcher);
            _saveDebounceTimer.Stop();

            _locationRefreshDebounceTimer = new DispatcherTimer(
                TimeSpan.FromMilliseconds(250),
                DispatcherPriority.Background,
                OnLocationRefreshDebounceTick,
                _dispatcher);
            _locationRefreshDebounceTimer.Stop();

            _excelService.WorkbookCatalogChanged += OnWorkbookContextChanged;
            _excelService.SheetCatalogChanged += OnWorkbookContextChanged;
            _excelService.ActiveWindowChanged += OnWorkbookContextChanged;
            _excelService.WorkbookNoteLocationsChanged += OnWorkbookNoteLocationsChanged;
            _excelService.WorkbookNotesMigrationRequested += OnWorkbookNotesMigrationRequested;

            SyncActiveWorkbookContext(forceReload: true);
        }

        public RangeObservableCollection<WorkbookNoteItem> Notes { get; }

        public ICollectionView VisibleNotes { get; }

        public RelayCommand NewNoteCommand { get; }

        public RelayCommand DeleteSelectedNoteCommand { get; }

        public RelayCommand GoToSelectedNoteCommand { get; }

        public RelayCommand ExportNotesCommand { get; }

        public RelayCommand ImportNotesCommand { get; }

        public string SearchText
        {
            get => _searchText;
            set => SetSearchText(value, refreshVisibleNotes: true);
        }

        public WorkbookNoteItem SelectedNote
        {
            get => _selectedNote;
            set
            {
                if (ReferenceEquals(_selectedNote, value))
                {
                    return;
                }

                _isChangingSelectedNote = true;
                try
                {
                    FlushPendingSave();
                    UnsubscribeFromSelectedNote();
                    _selectedNote = value;
                    SubscribeToSelectedNote();
                }
                finally
                {
                    _isChangingSelectedNote = false;
                }

                OnPropertyChanged();
                OnPropertyChanged(nameof(IsEditorEnabled));
                RaiseCommandStates();
            }
        }

        public string CurrentWorkbookLabel =>
            HasActiveWorkbook
                ? (string.IsNullOrWhiteSpace(_currentWorkbookName) ? _currentWorkbookKey : _currentWorkbookName)
                : "No active workbook";

        public bool HasActiveWorkbook => !string.IsNullOrWhiteSpace(_currentWorkbookKey);

        public bool HasNotes => Notes.Count > 0;

        public bool HasVisibleNotes
        {
            get => _hasVisibleNotes;
            private set => SetProperty(ref _hasVisibleNotes, value);
        }

        public bool HasSearchQuery => !string.IsNullOrWhiteSpace(_searchText);

        public bool IsEditorEnabled => SelectedNote != null;

        public bool CanCreateNote => HasActiveWorkbook;

        public bool CanDeleteSelectedNote => SelectedNote != null;

        public bool CanGoToSelectedNote => SelectedNote != null;

        public bool CanExportNotes => HasActiveWorkbook && HasNotes;

        public bool CanImportNotes => HasActiveWorkbook;

        public string StatusText
        {
            get => _statusText;
            private set => SetProperty(ref _statusText, value ?? string.Empty);
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            FlushPendingSave();
            _disposed = true;

            _saveDebounceTimer.Stop();
            _saveDebounceTimer.Tick -= OnSaveDebounceTick;
            _locationRefreshDebounceTimer.Stop();
            _locationRefreshDebounceTimer.Tick -= OnLocationRefreshDebounceTick;
            _excelService.WorkbookCatalogChanged -= OnWorkbookContextChanged;
            _excelService.SheetCatalogChanged -= OnWorkbookContextChanged;
            _excelService.ActiveWindowChanged -= OnWorkbookContextChanged;
            _excelService.WorkbookNoteLocationsChanged -= OnWorkbookNoteLocationsChanged;
            _excelService.WorkbookNotesMigrationRequested -= OnWorkbookNotesMigrationRequested;
            UnsubscribeFromSelectedNote();
        }

        private void OnWorkbookContextChanged(object sender, EventArgs e)
        {
            SyncActiveWorkbookContext(forceReload: false);
            QueueNamedRangeLocationRefresh();
        }

        private void OnWorkbookNoteLocationsChanged(object sender, EventArgs e)
        {
            QueueNamedRangeLocationRefresh();
        }

        private void SyncActiveWorkbookContext(bool forceReload)
        {
            RunOnDispatcher(() =>
            {
                if (_disposed)
                {
                    return;
                }

                var nextWorkbookKey = _excelService.GetActiveWorkbookKey();
                var nextWorkbookName = _excelService.GetActiveWorkbookName();
                var nextWorkbookFullPath = _excelService.GetActiveWorkbookFullPath();
                var nextNotesGroupKey = ExcelWorkbookIdentity.BuildNotesGroupKey(
                    nextWorkbookName,
                    nextWorkbookFullPath);
                var contextChanged =
                    forceReload ||
                    !ExcelWorkbookIdentity.EqualsKey(_currentWorkbookKey, nextWorkbookKey) ||
                    !ExcelWorkbookIdentity.EqualsKey(_currentNotesGroupKey, nextNotesGroupKey) ||
                    !string.Equals(_currentWorkbookName, nextWorkbookName, StringComparison.Ordinal) ||
                    !string.Equals(_currentWorkbookFullPath, nextWorkbookFullPath, StringComparison.Ordinal);

                if (!contextChanged)
                {
                    return;
                }

                SwitchWorkbookContext(
                    nextWorkbookKey,
                    nextNotesGroupKey,
                    nextWorkbookName,
                    nextWorkbookFullPath);
            });
        }

        private void SwitchWorkbookContext(
            string nextWorkbookKey,
            string nextNotesGroupKey,
            string nextWorkbookName,
            string nextWorkbookFullPath)
        {
            FlushPendingSave();
            SetSearchText(string.Empty, refreshVisibleNotes: false);

            _currentWorkbookKey = ExcelWorkbookIdentity.NormalizeKey(nextWorkbookKey);
            _currentNotesGroupKey = ExcelWorkbookIdentity.NormalizeKey(nextNotesGroupKey);
            _currentWorkbookName = nextWorkbookName ?? string.Empty;
            _currentWorkbookFullPath = nextWorkbookFullPath;

            OnPropertyChanged(nameof(CurrentWorkbookLabel));
            OnPropertyChanged(nameof(HasActiveWorkbook));
            RaiseCommandStates();

            LoadNotesForCurrentWorkbook();
        }

        private void LoadNotesForCurrentWorkbook()
        {
            StopPendingSave();

            if (!HasActiveWorkbook)
            {
                SelectedNote = null;
                Notes.Clear();
                RefreshVisibleNotes();
                OnPropertyChanged(nameof(HasNotes));
                OnPropertyChanged(nameof(IsEditorEnabled));
                RaiseCommandStates();
                StatusText = "No active workbook.";
                return;
            }

            var loadResult = _notesStoreService.LoadWorkbookNotes(
                _currentNotesGroupKey,
                _currentWorkbookKey,
                _currentWorkbookName,
                _currentWorkbookFullPath);

            var notes = loadResult.Document.Notes
                .Select(CreateNoteItem)
                .OrderByDescending(note => note.UpdatedAtUtc)
                .ToList();

            ReplaceNotes(notes, notes.FirstOrDefault());
            RefreshNamedRangeLocationsForCurrentWorkbook(persistChanges: true);
            StatusText = loadResult.HadReadError
                ? "Could not read this workbook's notes. Started with an empty list."
                : string.Format(
                    CultureInfo.CurrentCulture,
                    "Loaded {0} note(s).",
                    Notes.Count);
        }

        private void CreateNote()
        {
            if (!HasActiveWorkbook)
            {
                StatusText = "No active workbook.";
                return;
            }

            FlushPendingSave();
            SetSearchText(string.Empty, refreshVisibleNotes: true);

            var now = DateTime.UtcNow;
            var noteId = Guid.NewGuid().ToString("N");
            var sheetName = _excelService.GetActiveSheetName() ?? string.Empty;
            var cellAddress = _excelService.GetActiveCellAddress() ?? string.Empty;
            var namedRangeName = string.Empty;
            var namedRangeCreationFailed = false;

            if (ShouldUseNamedRangesForNewNotes())
            {
                var namedRangeResult = _excelService.TryCreateNoteNamedRangeForActiveCell(noteId);
                if (namedRangeResult?.IsSuccess == true)
                {
                    namedRangeName = namedRangeResult.NamedRangeName ?? string.Empty;
                    sheetName = string.IsNullOrWhiteSpace(namedRangeResult.SheetName)
                        ? sheetName
                        : namedRangeResult.SheetName;
                    cellAddress = string.IsNullOrWhiteSpace(namedRangeResult.CellAddress)
                        ? cellAddress
                        : namedRangeResult.CellAddress;
                }
                else
                {
                    namedRangeCreationFailed = true;
                }
            }

            var note = new WorkbookNoteItem
            {
                Id = noteId,
                Title = string.Empty,
                Body = string.Empty,
                WorkbookKey = _currentWorkbookKey,
                WorkbookName = _currentWorkbookName,
                SheetName = sheetName,
                CellAddress = cellAddress,
                NamedRangeName = namedRangeName,
                CreatedAtUtc = now,
                UpdatedAtUtc = now
            };

            Notes.Insert(0, note);
            RefreshVisibleNotes(note);
            OnPropertyChanged(nameof(HasNotes));
            RaiseCommandStates();
            PersistNotes(namedRangeCreationFailed ? "Saved note without named range." : "Saved.");
        }

        private void DeleteSelectedNote()
        {
            if (SelectedNote == null)
            {
                return;
            }

            StopPendingSave();

            var removedNote = SelectedNote;
            var removedIndex = GetVisibleNotesSnapshot()
                .FindIndex(note => ReferenceEquals(note, removedNote));
            _excelService.DeleteNoteNamedRange(
                string.IsNullOrWhiteSpace(removedNote.WorkbookKey) ? _currentWorkbookKey : removedNote.WorkbookKey,
                removedNote.NamedRangeName);
            Notes.Remove(removedNote);
            RefreshVisibleNotes(preferredVisibleIndex: removedIndex);

            OnPropertyChanged(nameof(HasNotes));
            RaiseCommandStates();
            PersistNotes("Deleted note.");
        }

        private void GoToSelectedNote()
        {
            if (SelectedNote == null)
            {
                return;
            }

            FlushPendingSave();
            StatusText = "Navigating...";

            var targetNote = SelectedNote;
            _excelService.ActivateNoteCell(
                targetNote.WorkbookKey,
                targetNote.SheetName,
                targetNote.CellAddress,
                targetNote.NamedRangeName,
                completion => RunOnDispatcher(() =>
                {
                    if (_disposed)
                    {
                        return;
                    }

                    if (completion?.IsSuccess == true)
                    {
                        ApplyResolvedLocationToNote(
                            targetNote,
                            completion.SheetName,
                            completion.CellAddress,
                            persistChanges: true);
                    }

                    StatusText = completion?.IsSuccess == true
                        ? string.Format(
                            CultureInfo.CurrentCulture,
                            "Navigated to {0}.",
                            targetNote.LocationText)
                        : "Cannot navigate to the saved note location.";
                }));
        }

        private void ExportNotes()
        {
            if (!HasActiveWorkbook || Notes.Count == 0)
            {
                StatusText = "No notes to export.";
                return;
            }

            FlushPendingSave();

            var dialog = new SaveFileDialog
            {
                AddExtension = true,
                DefaultExt = ".md",
                Filter = "Markdown files (*.md)|*.md|All files (*.*)|*.*",
                FileName = GetDefaultExportFileName(),
                InitialDirectory = GetDefaultNotesDirectory(),
                OverwritePrompt = true,
                Title = "Export notes"
            };

            if (dialog.ShowDialog() != true)
            {
                return;
            }

            try
            {
                var records = Notes
                    .OrderByDescending(note => note.UpdatedAtUtc)
                    .Select(CreateRecordFromNoteItem)
                    .ToList();
                var markdown = WorkbookNotesMarkdownService.ExportNotes(records, _currentWorkbookName);
                File.WriteAllText(dialog.FileName, markdown, Encoding.UTF8);
                StatusText = string.Format(
                    CultureInfo.CurrentCulture,
                    "Exported {0} note(s).",
                    records.Count);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ExportNotes), exception);
                StatusText = "Could not export notes right now.";
            }
        }

        private void ImportNotes()
        {
            if (!HasActiveWorkbook)
            {
                StatusText = "No active workbook.";
                return;
            }

            FlushPendingSave();

            var dialog = new OpenFileDialog
            {
                AddExtension = true,
                CheckFileExists = true,
                DefaultExt = ".md",
                Filter = "Markdown files (*.md)|*.md|All files (*.*)|*.*",
                InitialDirectory = GetDefaultNotesDirectory(),
                Multiselect = false,
                Title = "Import notes"
            };

            if (dialog.ShowDialog() != true)
            {
                return;
            }

            try
            {
                var markdown = File.ReadAllText(dialog.FileName, Encoding.UTF8);
                var importedRecords = WorkbookNotesMarkdownService.ImportNotes(markdown)
                    .Select(PrepareImportedRecord)
                    .ToList();
                var mergedRecords = MergeImportedRecords(importedRecords);
                var preferredNoteId = SelectedNote?.Id;
                var noteItems = mergedRecords
                    .Select(CreateNoteItem)
                    .ToList();
                var preferredSelection = ResolvePreferredSelection(noteItems, preferredNoteId);
                ReplaceNotes(noteItems, preferredSelection);
                PersistNotes(string.Format(
                    CultureInfo.CurrentCulture,
                    "Imported {0} note(s).",
                    importedRecords.Count));
            }
            catch (FormatException exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ImportNotes), exception);
                StatusText = "Could not import this Markdown file.";
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(ImportNotes), exception);
                StatusText = "Could not import notes right now.";
            }
        }

        private void OnWorkbookNotesMigrationRequested(object sender, WorkbookNotesMigrationEventArgs e)
        {
            RunOnDispatcherSync(() =>
            {
                if (_disposed ||
                    e == null ||
                    !ExcelWorkbookIdentity.EqualsKey(_currentNotesGroupKey, e.SourceNotesGroupKey))
                {
                    return;
                }

                FlushPendingSave();
            });
        }

        private void OnSaveDebounceTick(object sender, EventArgs e)
        {
            FlushPendingSave();
        }

        private void OnLocationRefreshDebounceTick(object sender, EventArgs e)
        {
            _locationRefreshDebounceTimer.Stop();
            RefreshNamedRangeLocationsForCurrentWorkbook(persistChanges: true);
        }

        private void SelectedNote_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (_disposed ||
                _isInternalNoteMutation ||
                sender != SelectedNote)
            {
                return;
            }

            if (e.PropertyName == nameof(WorkbookNoteItem.Title) ||
                e.PropertyName == nameof(WorkbookNoteItem.Body))
            {
                QueuePendingSave();
            }
        }

        private void QueuePendingSave()
        {
            if (!HasActiveWorkbook || SelectedNote == null)
            {
                return;
            }

            _hasPendingSave = true;
            _saveDebounceTimer.Stop();
            _saveDebounceTimer.Start();
            StatusText = "Saving...";
        }

        private void StopPendingSave()
        {
            _hasPendingSave = false;
            _saveDebounceTimer.Stop();
        }

        private void FlushPendingSave()
        {
            if (!_hasPendingSave)
            {
                return;
            }

            _saveDebounceTimer.Stop();
            _hasPendingSave = false;

            if (!HasActiveWorkbook || SelectedNote == null)
            {
                return;
            }

            _isInternalNoteMutation = true;
            try
            {
                SelectedNote.UpdatedAtUtc = DateTime.UtcNow;
                SelectedNote.WorkbookKey = _currentWorkbookKey;
                SelectedNote.WorkbookName = _currentWorkbookName;
            }
            finally
            {
                _isInternalNoteMutation = false;
            }

            MoveNoteToSortedPosition(SelectedNote);
            RefreshVisibleNotes(SelectedNote, allowSelectionChange: !_isChangingSelectedNote);
            PersistNotes();
        }

        private void QueueNamedRangeLocationRefresh()
        {
            RunOnDispatcher(() =>
            {
                if (_disposed)
                {
                    return;
                }

                _locationRefreshDebounceTimer.Stop();
                _locationRefreshDebounceTimer.Start();
            });
        }

        private void RefreshNamedRangeLocationsForCurrentWorkbook(bool persistChanges)
        {
            if (_disposed || !HasActiveWorkbook || Notes.Count == 0)
            {
                return;
            }

            var changed = false;
            foreach (var note in Notes)
            {
                if (note == null || string.IsNullOrWhiteSpace(note.NamedRangeName))
                {
                    continue;
                }

                var location = _excelService.TryResolveNoteNamedRange(_currentWorkbookKey, note.NamedRangeName);
                if (!location.IsResolved)
                {
                    continue;
                }

                changed |= ApplyResolvedLocationToNote(
                    note,
                    location.SheetName,
                    location.CellAddress,
                    persistChanges: false);
            }

            if (!changed)
            {
                return;
            }

            RefreshVisibleNotes(SelectedNote, allowSelectionChange: false);
            if (persistChanges)
            {
                PersistNotes(updateStatusText: false);
            }
        }

        private bool ApplyResolvedLocationToNote(
            WorkbookNoteItem note,
            string sheetName,
            string cellAddress,
            bool persistChanges)
        {
            if (note == null)
            {
                return false;
            }

            var changed = false;
            _isInternalNoteMutation = true;
            try
            {
                if (!string.IsNullOrWhiteSpace(sheetName) &&
                    !string.Equals(note.SheetName, sheetName, StringComparison.Ordinal))
                {
                    note.SheetName = sheetName;
                    changed = true;
                }

                if (!string.IsNullOrWhiteSpace(cellAddress) &&
                    !string.Equals(note.CellAddress, cellAddress, StringComparison.Ordinal))
                {
                    note.CellAddress = cellAddress;
                    changed = true;
                }
            }
            finally
            {
                _isInternalNoteMutation = false;
            }

            if (changed && persistChanges)
            {
                RefreshVisibleNotes(note, allowSelectionChange: false);
                PersistNotes(updateStatusText: false);
            }

            return changed;
        }

        private void PersistNotes(string successStatusText = "Saved.", bool updateStatusText = true)
        {
            try
            {
                var document = new WorkbookNotesDocument
                {
                    WorkbookKey = _currentNotesGroupKey,
                    WorkbookName = _currentWorkbookName,
                    FullPath = _currentWorkbookFullPath,
                    Notes = Notes
                        .OrderByDescending(note => note.UpdatedAtUtc)
                        .Select(note => new WorkbookNoteRecord
                        {
                            Id = note.Id,
                            Title = note.Title ?? string.Empty,
                            Body = note.Body ?? string.Empty,
                            WorkbookKey = _currentWorkbookKey,
                            WorkbookName = _currentWorkbookName,
                            SheetName = note.SheetName ?? string.Empty,
                            CellAddress = note.CellAddress ?? string.Empty,
                            NamedRangeName = note.NamedRangeName ?? string.Empty,
                            CreatedAtUtc = note.CreatedAtUtc.ToUniversalTime().ToString("o", CultureInfo.InvariantCulture),
                            UpdatedAtUtc = note.UpdatedAtUtc.ToUniversalTime().ToString("o", CultureInfo.InvariantCulture)
                        })
                        .ToList()
                };

                _notesStoreService.SaveWorkbookNotes(document);
                if (updateStatusText)
                {
                    StatusText = successStatusText;
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PersistNotes), exception);
                StatusText = "Could not save notes right now.";
            }
        }

        private void SetSearchText(string value, bool refreshVisibleNotes)
        {
            value ??= string.Empty;

            if (!string.Equals(_searchText, value, StringComparison.Ordinal))
            {
                _searchText = value;
                OnPropertyChanged(nameof(SearchText));
                OnPropertyChanged(nameof(HasSearchQuery));
            }

            if (refreshVisibleNotes)
            {
                RefreshVisibleNotes();
            }
        }

        private void ReplaceNotes(IReadOnlyList<WorkbookNoteItem> notes, WorkbookNoteItem preferredSelection)
        {
            SelectedNote = null;
            Notes.Clear();
            Notes.AddRange(notes ?? Array.Empty<WorkbookNoteItem>());
            RefreshVisibleNotes(preferredSelection);

            OnPropertyChanged(nameof(HasNotes));
            OnPropertyChanged(nameof(IsEditorEnabled));
            RaiseCommandStates();
        }

        private void RefreshVisibleNotes(
            WorkbookNoteItem preferredSelection = null,
            int? preferredVisibleIndex = null,
            bool allowSelectionChange = true)
        {
            VisibleNotes?.Refresh();

            var visibleNotes = GetVisibleNotesSnapshot();
            HasVisibleNotes = visibleNotes.Count > 0;

            if (!allowSelectionChange)
            {
                return;
            }

            var nextSelection = ResolveSelectionAfterRefresh(
                visibleNotes,
                preferredSelection,
                preferredVisibleIndex);

            if (!ReferenceEquals(_selectedNote, nextSelection))
            {
                SelectedNote = nextSelection;
            }
        }

        private List<WorkbookNoteItem> GetVisibleNotesSnapshot()
        {
            return VisibleNotes?
                .Cast<WorkbookNoteItem>()
                .Where(note => note != null)
                .ToList() ?? new List<WorkbookNoteItem>();
        }

        private WorkbookNoteItem ResolveSelectionAfterRefresh(
            IReadOnlyList<WorkbookNoteItem> visibleNotes,
            WorkbookNoteItem preferredSelection,
            int? preferredVisibleIndex)
        {
            if (visibleNotes == null || visibleNotes.Count == 0)
            {
                return null;
            }

            if (preferredSelection != null &&
                visibleNotes.Any(note => ReferenceEquals(note, preferredSelection)))
            {
                return preferredSelection;
            }

            if (_selectedNote != null &&
                visibleNotes.Any(note => ReferenceEquals(note, _selectedNote)))
            {
                return _selectedNote;
            }

            if (preferredVisibleIndex.HasValue)
            {
                var clampedIndex = Math.Max(0, Math.Min(preferredVisibleIndex.Value, visibleNotes.Count - 1));
                return visibleNotes[clampedIndex];
            }

            return visibleNotes[0];
        }

        private WorkbookNoteItem ResolvePreferredSelection(
            IReadOnlyList<WorkbookNoteItem> notes,
            string preferredNoteId)
        {
            if (notes == null || notes.Count == 0)
            {
                return null;
            }

            if (!string.IsNullOrWhiteSpace(preferredNoteId))
            {
                var matchedNote = notes.FirstOrDefault(note =>
                    string.Equals(note?.Id, preferredNoteId, StringComparison.OrdinalIgnoreCase));
                if (matchedNote != null)
                {
                    return matchedNote;
                }
            }

            return notes[0];
        }

        private bool FilterVisibleNote(object item)
        {
            if (item is not WorkbookNoteItem note)
            {
                return false;
            }

            var query = NormalizeSearchQuery(_searchText);
            if (string.IsNullOrEmpty(query))
            {
                return true;
            }

            return ContainsSearchText(note.Title, query) ||
                   ContainsSearchText(note.Body, query) ||
                   ContainsSearchText(note.SheetName, query) ||
                   ContainsSearchText(note.CellAddress, query);
        }

        private IReadOnlyList<WorkbookNoteRecord> MergeImportedRecords(IEnumerable<WorkbookNoteRecord> importedRecords)
        {
            var mergedById = new Dictionary<string, WorkbookNoteRecord>(StringComparer.OrdinalIgnoreCase);

            foreach (var note in Notes)
            {
                var record = CreateRecordFromNoteItem(note);
                if (!string.IsNullOrWhiteSpace(record.Id))
                {
                    mergedById[record.Id] = record;
                }
            }

            foreach (var importedRecord in importedRecords ?? Array.Empty<WorkbookNoteRecord>())
            {
                if (importedRecord == null || string.IsNullOrWhiteSpace(importedRecord.Id))
                {
                    continue;
                }

                if (mergedById.TryGetValue(importedRecord.Id, out var existingRecord))
                {
                    if (IsRecordNewer(importedRecord, existingRecord))
                    {
                        mergedById[importedRecord.Id] = importedRecord;
                    }

                    continue;
                }

                var duplicateId = FindDuplicateRecordId(mergedById, importedRecord);
                if (!string.IsNullOrWhiteSpace(duplicateId))
                {
                    if (IsRecordNewer(importedRecord, mergedById[duplicateId]))
                    {
                        importedRecord.Id = duplicateId;
                        mergedById[duplicateId] = importedRecord;
                    }

                    continue;
                }

                mergedById[importedRecord.Id] = importedRecord;
            }

            return mergedById.Values
                .OrderByDescending(record => ParseUtcDate(record.UpdatedAtUtc))
                .ToList();
        }

        private WorkbookNoteRecord CreateRecordFromNoteItem(WorkbookNoteItem note)
        {
            var now = DateTime.UtcNow;
            var createdAtUtc = note == null || note.CreatedAtUtc == DateTime.MinValue
                ? now
                : note.CreatedAtUtc.ToUniversalTime();
            var updatedAtUtc = note == null || note.UpdatedAtUtc == DateTime.MinValue
                ? createdAtUtc
                : note.UpdatedAtUtc.ToUniversalTime();

            return new WorkbookNoteRecord
            {
                Id = note?.Id ?? string.Empty,
                Title = note?.Title ?? string.Empty,
                Body = note?.Body ?? string.Empty,
                WorkbookKey = _currentWorkbookKey,
                WorkbookName = _currentWorkbookName,
                SheetName = note?.SheetName ?? string.Empty,
                CellAddress = note?.CellAddress ?? string.Empty,
                NamedRangeName = note?.NamedRangeName ?? string.Empty,
                CreatedAtUtc = createdAtUtc.ToString("o", CultureInfo.InvariantCulture),
                UpdatedAtUtc = updatedAtUtc.ToString("o", CultureInfo.InvariantCulture)
            };
        }

        private WorkbookNoteRecord PrepareImportedRecord(WorkbookNoteRecord record)
        {
            var createdAtUtc = ParseUtcDate(record.CreatedAtUtc);
            var updatedAtUtc = ParseUtcDate(record.UpdatedAtUtc);
            if (updatedAtUtc < createdAtUtc)
            {
                updatedAtUtc = createdAtUtc;
            }

            var sheetName = record.SheetName ?? string.Empty;
            var cellAddress = record.CellAddress ?? string.Empty;
            var namedRangeName = record.NamedRangeName ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(namedRangeName))
            {
                var location = _excelService.TryResolveNoteNamedRange(_currentWorkbookKey, namedRangeName);
                if (location.IsResolved)
                {
                    sheetName = location.SheetName ?? sheetName;
                    cellAddress = location.CellAddress ?? cellAddress;
                }
                else
                {
                    namedRangeName = string.Empty;
                }
            }

            return new WorkbookNoteRecord
            {
                Id = record.Id,
                Title = record.Title ?? string.Empty,
                Body = record.Body ?? string.Empty,
                WorkbookKey = _currentWorkbookKey,
                WorkbookName = _currentWorkbookName,
                SheetName = sheetName,
                CellAddress = cellAddress,
                NamedRangeName = namedRangeName,
                CreatedAtUtc = createdAtUtc.ToString("o", CultureInfo.InvariantCulture),
                UpdatedAtUtc = updatedAtUtc.ToString("o", CultureInfo.InvariantCulture)
            };
        }

        private static string FindDuplicateRecordId(
            IReadOnlyDictionary<string, WorkbookNoteRecord> existingRecords,
            WorkbookNoteRecord importedRecord)
        {
            foreach (var pair in existingRecords)
            {
                if (RecordsHaveSameContent(pair.Value, importedRecord))
                {
                    return pair.Key;
                }
            }

            return null;
        }

        private static bool RecordsHaveSameContent(WorkbookNoteRecord left, WorkbookNoteRecord right)
        {
            return string.Equals(left?.Title ?? string.Empty, right?.Title ?? string.Empty, StringComparison.Ordinal) &&
                   string.Equals(NormalizeContentForCompare(left?.Body), NormalizeContentForCompare(right?.Body), StringComparison.Ordinal) &&
                   string.Equals(left?.SheetName ?? string.Empty, right?.SheetName ?? string.Empty, StringComparison.Ordinal) &&
                   string.Equals(left?.CellAddress ?? string.Empty, right?.CellAddress ?? string.Empty, StringComparison.Ordinal);
        }

        private static bool IsRecordNewer(WorkbookNoteRecord candidateRecord, WorkbookNoteRecord existingRecord)
        {
            return ParseUtcDate(candidateRecord?.UpdatedAtUtc) > ParseUtcDate(existingRecord?.UpdatedAtUtc);
        }

        private static string NormalizeContentForCompare(string value)
        {
            return (value ?? string.Empty)
                .Replace("\r\n", "\n")
                .Replace("\r", "\n");
        }

        private static string NormalizeSearchQuery(string value)
        {
            return string.IsNullOrWhiteSpace(value)
                ? string.Empty
                : value.Trim();
        }

        private static bool ContainsSearchText(string value, string query)
        {
            return !string.IsNullOrEmpty(query) &&
                   !string.IsNullOrEmpty(value) &&
                   value.IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0;
        }

        private static bool ShouldUseNamedRangesForNewNotes()
        {
            return AddInContext.PaneStateService?.CurrentState.UseNamedRangesForNotes != false;
        }

        private string GetDefaultNotesDirectory()
        {
            if (!string.IsNullOrWhiteSpace(_currentWorkbookFullPath))
            {
                var workbookDirectory = Path.GetDirectoryName(_currentWorkbookFullPath);
                if (!string.IsNullOrWhiteSpace(workbookDirectory) &&
                    Directory.Exists(workbookDirectory))
                {
                    return workbookDirectory;
                }
            }

            return Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        }

        private string GetDefaultExportFileName()
        {
            var baseName = string.IsNullOrWhiteSpace(_currentWorkbookName)
                ? "XL Hub Notes"
                : Path.GetFileNameWithoutExtension(_currentWorkbookName);

            foreach (var invalidChar in Path.GetInvalidFileNameChars())
            {
                baseName = baseName.Replace(invalidChar, '_');
            }

            return string.Format(
                CultureInfo.InvariantCulture,
                "{0}-notes.md",
                string.IsNullOrWhiteSpace(baseName) ? "XL Hub Notes" : baseName);
        }

        private WorkbookNoteItem CreateNoteItem(WorkbookNoteRecord record)
        {
            var createdAtUtc = ParseUtcDate(record.CreatedAtUtc);
            var updatedAtUtc = ParseUtcDate(record.UpdatedAtUtc);

            return new WorkbookNoteItem
            {
                Id = record.Id,
                Title = record.Title ?? string.Empty,
                Body = record.Body ?? string.Empty,
                WorkbookKey = _currentWorkbookKey,
                WorkbookName = _currentWorkbookName,
                SheetName = record.SheetName ?? string.Empty,
                CellAddress = record.CellAddress ?? string.Empty,
                NamedRangeName = record.NamedRangeName ?? string.Empty,
                CreatedAtUtc = createdAtUtc,
                UpdatedAtUtc = updatedAtUtc < createdAtUtc ? createdAtUtc : updatedAtUtc
            };
        }

        private static DateTime ParseUtcDate(string value)
        {
            if (DateTime.TryParse(
                    value,
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
                    out var parsedDate))
            {
                return parsedDate;
            }

            return DateTime.UtcNow;
        }

        private void MoveNoteToSortedPosition(WorkbookNoteItem note)
        {
            if (note == null)
            {
                return;
            }

            var oldIndex = Notes.IndexOf(note);
            if (oldIndex < 0)
            {
                return;
            }

            var newIndex = 0;
            while (newIndex < Notes.Count &&
                   !ReferenceEquals(Notes[newIndex], note) &&
                   Notes[newIndex].UpdatedAtUtc >= note.UpdatedAtUtc)
            {
                newIndex++;
            }

            if (newIndex > oldIndex)
            {
                newIndex--;
            }

            if (newIndex >= 0 && newIndex < Notes.Count && newIndex != oldIndex)
            {
                Notes.Move(oldIndex, newIndex);
            }
        }

        private void SubscribeToSelectedNote()
        {
            if (_selectedNote != null)
            {
                _selectedNote.PropertyChanged += SelectedNote_PropertyChanged;
            }
        }

        private void UnsubscribeFromSelectedNote()
        {
            if (_selectedNote != null)
            {
                _selectedNote.PropertyChanged -= SelectedNote_PropertyChanged;
            }
        }

        private void RaiseCommandStates()
        {
            NewNoteCommand.RaiseCanExecuteChanged();
            DeleteSelectedNoteCommand.RaiseCanExecuteChanged();
            GoToSelectedNoteCommand.RaiseCanExecuteChanged();
            ExportNotesCommand.RaiseCanExecuteChanged();
            ImportNotesCommand.RaiseCanExecuteChanged();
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

        private void RunOnDispatcherSync(Action action)
        {
            if (_dispatcher.CheckAccess())
            {
                action();
                return;
            }

            _dispatcher.Invoke(action);
        }
    }
}

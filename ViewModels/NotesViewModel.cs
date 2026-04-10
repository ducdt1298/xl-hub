using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Threading;
using Microsoft.Win32;
using XlPilot.Models;
using XlPilot.Services;

namespace XlPilot.ViewModels
{
    internal sealed class NotesViewModel : BaseViewModel, IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly WorkbookNotesStoreService _notesStoreService;
        private readonly Dispatcher _dispatcher;
        private readonly DispatcherTimer _saveDebounceTimer;

        private WorkbookNoteItem _selectedNote;
        private string _currentWorkbookKey;
        private string _currentNotesGroupKey;
        private string _currentWorkbookName;
        private string _currentWorkbookFullPath;
        private string _statusText = string.Empty;
        private bool _hasPendingSave;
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

            _excelService.WorkbookCatalogChanged += OnWorkbookContextChanged;
            _excelService.SheetCatalogChanged += OnWorkbookContextChanged;
            _excelService.ActiveWindowChanged += OnWorkbookContextChanged;
            _excelService.WorkbookNotesMigrationRequested += OnWorkbookNotesMigrationRequested;

            SyncActiveWorkbookContext(forceReload: true);
        }

        public RangeObservableCollection<WorkbookNoteItem> Notes { get; }

        public RelayCommand NewNoteCommand { get; }

        public RelayCommand DeleteSelectedNoteCommand { get; }

        public RelayCommand GoToSelectedNoteCommand { get; }

        public RelayCommand ExportNotesCommand { get; }

        public RelayCommand ImportNotesCommand { get; }

        public WorkbookNoteItem SelectedNote
        {
            get => _selectedNote;
            set
            {
                if (ReferenceEquals(_selectedNote, value))
                {
                    return;
                }

                FlushPendingSave();
                UnsubscribeFromSelectedNote();
                _selectedNote = value;
                SubscribeToSelectedNote();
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
            _excelService.WorkbookCatalogChanged -= OnWorkbookContextChanged;
            _excelService.SheetCatalogChanged -= OnWorkbookContextChanged;
            _excelService.ActiveWindowChanged -= OnWorkbookContextChanged;
            _excelService.WorkbookNotesMigrationRequested -= OnWorkbookNotesMigrationRequested;
            UnsubscribeFromSelectedNote();
        }

        private void OnWorkbookContextChanged(object sender, EventArgs e)
        {
            SyncActiveWorkbookContext(forceReload: false);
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

            SelectedNote = null;
            Notes.Clear();
            Notes.AddRange(notes);
            SelectedNote = Notes.FirstOrDefault();

            OnPropertyChanged(nameof(HasNotes));
            OnPropertyChanged(nameof(IsEditorEnabled));
            RaiseCommandStates();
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

            var now = DateTime.UtcNow;
            var note = new WorkbookNoteItem
            {
                Id = Guid.NewGuid().ToString("N"),
                Title = string.Empty,
                Body = string.Empty,
                WorkbookKey = _currentWorkbookKey,
                WorkbookName = _currentWorkbookName,
                SheetName = _excelService.GetActiveSheetName() ?? string.Empty,
                CellAddress = _excelService.GetActiveCellAddress() ?? string.Empty,
                CreatedAtUtc = now,
                UpdatedAtUtc = now
            };

            Notes.Insert(0, note);
            SelectedNote = note;
            OnPropertyChanged(nameof(HasNotes));
            RaiseCommandStates();
            PersistNotes();
        }

        private void DeleteSelectedNote()
        {
            if (SelectedNote == null)
            {
                return;
            }

            StopPendingSave();

            var removedNote = SelectedNote;
            var removedIndex = Notes.IndexOf(removedNote);
            Notes.Remove(removedNote);

            if (Notes.Count == 0)
            {
                SelectedNote = null;
            }
            else
            {
                var nextIndex = Math.Max(0, Math.Min(removedIndex, Notes.Count - 1));
                SelectedNote = Notes[nextIndex];
            }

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
            _excelService.ActivateCell(
                targetNote.WorkbookKey,
                targetNote.SheetName,
                targetNote.CellAddress,
                completion => RunOnDispatcher(() =>
                {
                    if (_disposed)
                    {
                        return;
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

                SelectedNote = null;
                Notes.Clear();
                Notes.AddRange(mergedRecords.Select(CreateNoteItem));
                SelectedNote = Notes.FirstOrDefault();

                OnPropertyChanged(nameof(HasNotes));
                OnPropertyChanged(nameof(IsEditorEnabled));
                RaiseCommandStates();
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
            PersistNotes();
        }

        private void PersistNotes(string successStatusText = "Saved.")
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
                            CreatedAtUtc = note.CreatedAtUtc.ToUniversalTime().ToString("o", CultureInfo.InvariantCulture),
                            UpdatedAtUtc = note.UpdatedAtUtc.ToUniversalTime().ToString("o", CultureInfo.InvariantCulture)
                        })
                        .ToList()
                };

                _notesStoreService.SaveWorkbookNotes(document);
                StatusText = successStatusText;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(PersistNotes), exception);
                StatusText = "Could not save notes right now.";
            }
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

            return new WorkbookNoteRecord
            {
                Id = record.Id,
                Title = record.Title ?? string.Empty,
                Body = record.Body ?? string.Empty,
                WorkbookKey = _currentWorkbookKey,
                WorkbookName = _currentWorkbookName,
                SheetName = record.SheetName ?? string.Empty,
                CellAddress = record.CellAddress ?? string.Empty,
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
                ? "XL Pilot Notes"
                : Path.GetFileNameWithoutExtension(_currentWorkbookName);

            foreach (var invalidChar in Path.GetInvalidFileNameChars())
            {
                baseName = baseName.Replace(invalidChar, '_');
            }

            return string.Format(
                CultureInfo.InvariantCulture,
                "{0}-notes.md",
                string.IsNullOrWhiteSpace(baseName) ? "XL Pilot Notes" : baseName);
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

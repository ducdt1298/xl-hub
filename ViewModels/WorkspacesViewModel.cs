using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;
using XlHub.Models;
using XlHub.Services;
using XlHub.UI;

namespace XlHub.ViewModels
{
    internal sealed class WorkspacesViewModel : BaseViewModel, IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly WorkspaceStoreService _workspaceStoreService;
        private readonly Dispatcher _dispatcher;

        private WorkspaceListItem _selectedWorkspace;
        private string _workspaceName;
        private string _workspaceReviewSummaryText = string.Empty;
        private bool _suppressNextStoreRefresh;
        private bool _disposed;

        internal WorkspacesViewModel(
            ExcelInteropService excelService,
            WorkspaceStoreService workspaceStoreService)
        {
            _excelService = excelService ?? throw new ArgumentNullException(nameof(excelService));
            _workspaceStoreService = workspaceStoreService ?? throw new ArgumentNullException(nameof(workspaceStoreService));
            _dispatcher = Dispatcher.CurrentDispatcher;

            Workspaces = new ObservableCollection<WorkspaceListItem>();
            EditableWorkbooks = new ObservableCollection<WorkspaceWorkbookItem>();
            FamilyReviewItems = new ObservableCollection<WorkspaceFamilyReviewItem>();

            OpenSelectedWorkspaceCommand = new RelayCommand(
                _ => OpenSelectedWorkspace(),
                _ => SelectedWorkspace != null && EditableWorkbooks.Any(item => item.IsChecked));

            SaveSelectedWorkspaceCommand = new RelayCommand(
                _ => SaveSelectedWorkspace(),
                _ => SelectedWorkspace != null);

            DeleteSelectedWorkspaceCommand = new RelayCommand(
                _ => DeleteSelectedWorkspace(),
                _ => SelectedWorkspace != null);

            _excelService.WorkbookCatalogChanged += OnWorkbookCatalogChanged;
            _workspaceStoreService.StoreChanged += OnWorkspaceStoreChanged;
            RefreshWorkspaceList(selectedId: null);
        }

        internal event EventHandler WorkspaceOpened;

        public ObservableCollection<WorkspaceListItem> Workspaces { get; }

        public ObservableCollection<WorkspaceWorkbookItem> EditableWorkbooks { get; }

        public ObservableCollection<WorkspaceFamilyReviewItem> FamilyReviewItems { get; }

        public RelayCommand OpenSelectedWorkspaceCommand { get; }

        public RelayCommand SaveSelectedWorkspaceCommand { get; }

        public RelayCommand DeleteSelectedWorkspaceCommand { get; }

        public WorkspaceListItem SelectedWorkspace
        {
            get => _selectedWorkspace;
            set
            {
                if (!SetProperty(ref _selectedWorkspace, value))
                {
                    return;
                }

                if (_selectedWorkspace == null)
                {
                    ClearDetail();
                }
                else
                {
                    LoadDetail(_selectedWorkspace);
                }

                OnPropertyChanged(nameof(HasSelectedWorkspace));
                RaiseCommandStateChanged();
            }
        }

        public string WorkspaceName
        {
            get => _workspaceName;
            set => SetProperty(ref _workspaceName, value);
        }

        public bool HasSelectedWorkspace => SelectedWorkspace != null;

        public bool HasWorkspaces => Workspaces.Count > 0;

        public string WorkspaceCountText => string.Format("{0} saved", Workspaces.Count);

        public string WorkspaceReviewSummaryText
        {
            get => _workspaceReviewSummaryText;
            private set
            {
                if (SetProperty(ref _workspaceReviewSummaryText, value ?? string.Empty))
                {
                    OnPropertyChanged(nameof(HasWorkspaceReviewSummary));
                }
            }
        }

        public bool HasWorkspaceReviewSummary => !string.IsNullOrWhiteSpace(WorkspaceReviewSummaryText);

        public bool HasFamilyReviewItems => FamilyReviewItems.Count > 0;

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _excelService.WorkbookCatalogChanged -= OnWorkbookCatalogChanged;
            _workspaceStoreService.StoreChanged -= OnWorkspaceStoreChanged;
            UnsubscribeEditableWorkbookItems();
        }

        internal void SaveWorkspaceEntry(WorkspaceEntry entry)
        {
            if (entry == null)
            {
                return;
            }

            try
            {
                _suppressNextStoreRefresh = true;
                _workspaceStoreService.Save(entry);
                RefreshWorkspaceList(entry.Id);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SaveWorkspaceEntry), exception);
                MessageBox.Show(
                    "Could not save this workspace right now.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                _suppressNextStoreRefresh = false;
            }
        }

        internal void RefreshWorkspaceList(string selectedId)
        {
            var nextSelectedId = selectedId ?? SelectedWorkspace?.Id;
            var workspaceItems = _workspaceStoreService.LoadAll()
                .OrderBy(item => item.Name, StringComparer.CurrentCultureIgnoreCase)
                .Select(CreateWorkspaceListItem)
                .ToList();

            RunOnDispatcher(() =>
            {
                Workspaces.Clear();
                foreach (var workspaceItem in workspaceItems)
                {
                    Workspaces.Add(workspaceItem);
                }

                OnPropertyChanged(nameof(HasWorkspaces));
                OnPropertyChanged(nameof(WorkspaceCountText));

                var nextSelected = !string.IsNullOrWhiteSpace(nextSelectedId)
                    ? Workspaces.FirstOrDefault(item =>
                        string.Equals(item.Id, nextSelectedId, StringComparison.OrdinalIgnoreCase))
                    : null;

                SelectedWorkspace = nextSelected;
                if (nextSelected == null)
                {
                    ClearDetail();
                }
            });
        }

        private WorkspaceListItem CreateWorkspaceListItem(WorkspaceEntry entry)
        {
            var item = new WorkspaceListItem(
                entry,
                OpenWorkspaceItem,
                DeleteWorkspaceItem,
                CloseWorkspaceWorkbooksItem,
                CanCloseWorkspaceWorkbooks);
            item.ApplySummary(AnalyzeWorkspaceSummary(entry));
            return item;
        }

        private void OpenWorkspaceItem(WorkspaceListItem item)
        {
            SelectedWorkspace = item;
            OpenSelectedWorkspace();
        }

        private void DeleteWorkspaceItem(WorkspaceListItem item)
        {
            SelectedWorkspace = item;
            DeleteSelectedWorkspace();
        }

        private void CloseWorkspaceWorkbooksItem(WorkspaceListItem item)
        {
            var openWorkbookKeys = GetOpenWorkspaceWorkbookKeys(item);
            foreach (var workbookKey in openWorkbookKeys)
            {
                _excelService.CloseWorkbook(workbookKey);
            }
        }

        private bool CanCloseWorkspaceWorkbooks(WorkspaceListItem item)
        {
            return GetOpenWorkspaceWorkbookKeys(item).Count > 0;
        }

        private void LoadDetail(WorkspaceListItem workspaceItem)
        {
            WorkspaceName = workspaceItem?.Name ?? string.Empty;

            ReplaceEditableWorkbooks(BuildEditableWorkbooks(workspaceItem?.Entry));
            RefreshEditableWorkbookState();
        }

        private void ReplaceEditableWorkbooks(IEnumerable<WorkspaceWorkbookItem> items)
        {
            UnsubscribeEditableWorkbookItems();
            EditableWorkbooks.Clear();
            foreach (var item in items ?? Array.Empty<WorkspaceWorkbookItem>())
            {
                EditableWorkbooks.Add(item);
                item.PropertyChanged += EditableWorkbookItem_PropertyChanged;
            }
        }

        private void UnsubscribeEditableWorkbookItems()
        {
            foreach (var item in EditableWorkbooks)
            {
                item.PropertyChanged -= EditableWorkbookItem_PropertyChanged;
            }
        }

        private IReadOnlyList<WorkspaceWorkbookItem> BuildEditableWorkbooks(WorkspaceEntry entry)
        {
            var items = new List<WorkspaceWorkbookItem>();
            if (entry == null)
            {
                return items;
            }

            var currentOpenWorkbooks = GetOpenWorkbookLookup();
            var savedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var workspaceWorkbook in entry.Workbooks ?? new List<WorkspaceWorkbookRef>())
            {
                var normalizedPath = NormalizePath(workspaceWorkbook.FullPath);
                if (!string.IsNullOrWhiteSpace(normalizedPath))
                {
                    savedPaths.Add(normalizedPath);
                }

                items.Add(CreateWorkspaceWorkbookItem(
                    workspaceWorkbook.Name,
                    workspaceWorkbook.FullPath,
                    isChecked: true,
                    wasInWorkspaceOriginally: true,
                    addedBySuggestion: false,
                    isOpen: currentOpenWorkbooks.ContainsKey(normalizedPath)));
            }

            foreach (var openWorkbook in currentOpenWorkbooks.Values)
            {
                var normalizedPath = NormalizePath(openWorkbook.FullPath);
                if (savedPaths.Contains(normalizedPath))
                {
                    continue;
                }

                items.Add(CreateWorkspaceWorkbookItem(
                    openWorkbook.Name,
                    openWorkbook.FullPath,
                    isChecked: false,
                    wasInWorkspaceOriginally: false,
                    addedBySuggestion: false,
                    isOpen: true));
            }

            return items;
        }

        private WorkspaceWorkbookItem CreateWorkspaceWorkbookItem(
            string name,
            string fullPath,
            bool isChecked,
            bool wasInWorkspaceOriginally,
            bool addedBySuggestion,
            bool isOpen)
        {
            var item = new WorkspaceWorkbookItem
            {
                Name = name ?? string.Empty,
                FullPath = fullPath ?? string.Empty,
                OriginalName = wasInWorkspaceOriginally ? (name ?? string.Empty) : string.Empty,
                OriginalFullPath = wasInWorkspaceOriginally ? (fullPath ?? string.Empty) : string.Empty,
                IsChecked = isChecked,
                WasInWorkspaceOriginally = wasInWorkspaceOriginally,
                AddedBySuggestion = addedBySuggestion,
                IsOpen = isOpen
            };

            item.UseSuggestedVersionCommand = new RelayCommand(
                _ => UseSuggestedVersion(item),
                _ => item.CanUseSuggestedVersion);
            item.OpenWorkspaceWorkbookCommand = new RelayCommand(
                _ => OpenSingleWorkspaceWorkbook(item),
                _ => item.CanOpenWorkspaceWorkbook);
            item.CloseWorkspaceWorkbookCommand = new RelayCommand(
                _ => CloseSingleWorkspaceWorkbook(item),
                _ => item.CanCloseWorkspaceWorkbook);
            item.RevealInFileExplorerCommand = new RelayCommand(
                _ => RevealWorkspaceWorkbookInExplorer(item),
                _ => item.CanRevealInFileExplorer);
            return item;
        }

        private void EditableWorkbookItem_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (_disposed ||
                sender is not WorkspaceWorkbookItem item ||
                e.PropertyName != nameof(WorkspaceWorkbookItem.IsChecked))
            {
                return;
            }

            if (!item.WasInWorkspaceOriginally &&
                !item.AddedBySuggestion &&
                !item.IsChecked &&
                !item.IsOpen)
            {
                EditableWorkbooks.Remove(item);
                item.PropertyChanged -= EditableWorkbookItem_PropertyChanged;
            }

            RefreshEditableWorkbookState();
        }

        private void RefreshEditableWorkbookState()
        {
            SynchronizeOpenWorkbookCandidates();
            ApplyWorkspaceReviewState();
            RaiseCommandStateChanged();
        }

        private void SynchronizeOpenWorkbookCandidates()
        {
            var openWorkbooks = GetOpenWorkbookLookup();
            var existingPaths = new HashSet<string>(
                EditableWorkbooks
                    .Where(item => HasWorkspacePath(item.FullPath))
                    .Select(item => NormalizePath(item.FullPath)),
                StringComparer.OrdinalIgnoreCase);

            foreach (var item in EditableWorkbooks.ToList())
            {
                item.IsOpen = HasWorkspacePath(item.FullPath) &&
                              openWorkbooks.ContainsKey(NormalizePath(item.FullPath));
            }

            foreach (var openWorkbook in openWorkbooks.Values)
            {
                var normalizedPath = NormalizePath(openWorkbook.FullPath);
                if (existingPaths.Contains(normalizedPath))
                {
                    continue;
                }

                var extraItem = CreateWorkspaceWorkbookItem(
                    openWorkbook.Name,
                    openWorkbook.FullPath,
                    isChecked: false,
                    wasInWorkspaceOriginally: false,
                    addedBySuggestion: false,
                    isOpen: true);
                EditableWorkbooks.Add(extraItem);
                extraItem.PropertyChanged += EditableWorkbookItem_PropertyChanged;
                existingPaths.Add(normalizedPath);
            }

            foreach (var item in EditableWorkbooks.ToList())
            {
                if (item.WasInWorkspaceOriginally ||
                    item.AddedBySuggestion ||
                    item.IsChecked ||
                    item.IsOpen)
                {
                    continue;
                }

                EditableWorkbooks.Remove(item);
                item.PropertyChanged -= EditableWorkbookItem_PropertyChanged;
            }
        }

        private void ApplyWorkspaceReviewState()
        {
            foreach (var item in EditableWorkbooks)
            {
                ApplyUncheckedState(item);
            }

            var checkedItems = EditableWorkbooks
                .Where(item => item.IsChecked && HasWorkspacePath(item.FullPath))
                .ToList();
            var groupedItems = new HashSet<WorkspaceWorkbookItem>();
            var groups = new Dictionary<string, WorkspaceVersionGroupContext>(StringComparer.OrdinalIgnoreCase);

            foreach (var item in checkedItems)
            {
                if (!WorkbookVersionFamilyResolver.TryParseFile(item.FullPath, out var fileInfo))
                {
                    continue;
                }

                groupedItems.Add(item);
                if (!groups.TryGetValue(fileInfo.FamilyKey, out var groupContext))
                {
                    groupContext = new WorkspaceVersionGroupContext(fileInfo.FamilyKey, fileInfo.DirectoryPath, fileInfo.Extension);
                    groups[fileInfo.FamilyKey] = groupContext;
                }

                groupContext.Items.Add(item);
                groupContext.FileInfoByItem[item] = fileInfo;
            }

            FamilyReviewItems.Clear();
            foreach (var group in groups.Values)
            {
                AnalyzeWorkspaceVersionGroup(group);
            }

            foreach (var item in checkedItems.Where(item => !groupedItems.Contains(item)))
            {
                ApplyStandardCheckedState(item);
            }

            UpdateWorkspaceReviewSummary();
            UpdateSelectedWorkspaceListSummaryFromDraft();
            OnPropertyChanged(nameof(HasFamilyReviewItems));
        }

        private void AnalyzeWorkspaceVersionGroup(WorkspaceVersionGroupContext group)
        {
            if (group == null || group.Items.Count == 0)
            {
                return;
            }

            if (!TryScanGroupCandidates(group, out var siblingCandidates, out var scanErrorMessage))
            {
                foreach (var item in group.Items)
                {
                    ApplyScanErrorState(item, scanErrorMessage);
                }

                AddFamilyReviewItem(CreateScanErrorFamilyReview(
                    group,
                    group.FileInfoByItem.Values.FirstOrDefault()?.FamilyDisplayName,
                    scanErrorMessage));
                return;
            }

            var checkedPaths = new HashSet<string>(
                group.Items
                    .Where(item => HasWorkspacePath(item.FullPath))
                    .Select(item => NormalizePath(item.FullPath)),
                StringComparer.OrdinalIgnoreCase);
            var externalCandidates = siblingCandidates
                .Where(candidate => !checkedPaths.Contains(candidate.NormalizedFullPath))
                .ToList();

            if (group.Items.Count == 1)
            {
                AnalyzeSingleReferenceGroup(group, externalCandidates);
                return;
            }

            AnalyzePinnedMultiVersionGroup(group, externalCandidates);
        }

        private bool TryScanGroupCandidates(
            WorkspaceVersionGroupContext group,
            out List<WorkbookVersionFileInfo> candidates,
            out string errorMessage)
        {
            candidates = new List<WorkbookVersionFileInfo>();
            errorMessage = null;

            if (group == null || string.IsNullOrWhiteSpace(group.DirectoryPath))
            {
                return true;
            }

            if (!Directory.Exists(group.DirectoryPath))
            {
                return true;
            }

            try
            {
                var searchPattern = "*" + (group.Extension ?? string.Empty);
                foreach (var filePath in Directory.EnumerateFiles(group.DirectoryPath, searchPattern, SearchOption.TopDirectoryOnly))
                {
                    if (!WorkbookVersionFamilyResolver.TryParseFile(filePath, out var fileInfo) ||
                        !string.Equals(fileInfo.FamilyKey, group.FamilyKey, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    candidates.Add(fileInfo);
                }

                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryScanGroupCandidates), exception);
                errorMessage = exception is UnauthorizedAccessException
                    ? "Could not read this folder to check for newer workbook versions."
                    : "Could not scan this folder for workbook version updates.";
                return false;
            }
        }

        private void AnalyzeSingleReferenceGroup(
            WorkspaceVersionGroupContext group,
            IReadOnlyList<WorkbookVersionFileInfo> externalCandidates)
        {
            var item = group.Items[0];
            var currentInfo = group.FileInfoByItem[item];
            var currentFileExists = File.Exists(item.FullPath);
            var analysis = AnalyzeExternalCandidates(currentInfo, externalCandidates);

            if (!currentFileExists)
            {
                if (analysis.HasClearSuggestion)
                {
                    ApplyReplacementAvailableState(item, analysis.SuggestedCandidate);
                }
                else if (analysis.HasManualReviewIssue)
                {
                    ApplyMissingManualReviewState(item);
                }
                else
                {
                    ApplyMissingState(item);
                }

                return;
            }

            if (analysis.HasClearSuggestion)
            {
                ApplyUpdateAvailableState(item, analysis.SuggestedCandidate);
            }
            else if (analysis.HasManualReviewIssue)
            {
                ApplyAmbiguousUpdateState(item);
            }
            else
            {
                ApplyStandardCheckedState(item);
            }
        }

        private void AnalyzePinnedMultiVersionGroup(
            WorkspaceVersionGroupContext group,
            IReadOnlyList<WorkbookVersionFileInfo> externalCandidates)
        {
            foreach (var item in group.Items)
            {
                if (File.Exists(item.FullPath))
                {
                    ApplyPinnedState(item);
                }
                else
                {
                    ApplyPinnedMissingState(item);
                }
            }

            var orderedMemberInfo = group.Items
                .Select(item => group.FileInfoByItem[item])
                .ToList();
            if (orderedMemberInfo.Count == 0 || externalCandidates == null || externalCandidates.Count == 0)
            {
                return;
            }

            var comparableKinds = orderedMemberInfo
                .Select(info => info.VersionKind)
                .Distinct()
                .ToList();
            if (comparableKinds.Count != 1)
            {
                AddFamilyReviewItem(CreateAmbiguousFamilyReview(
                    group,
                    orderedMemberInfo,
                    "Multiple version styles exist in this workspace family. Review manually before adding newer files."));
                return;
            }

            var newestCurrent = orderedMemberInfo[0];
            for (var index = 1; index < orderedMemberInfo.Count; index++)
            {
                if (!WorkbookVersionFamilyResolver.TryCompareVersions(newestCurrent, orderedMemberInfo[index], out var comparison))
                {
                    AddFamilyReviewItem(CreateAmbiguousFamilyReview(
                        group,
                        orderedMemberInfo,
                        "Could not compare all versions in this workspace family."));
                    return;
                }

                if (comparison < 0)
                {
                    newestCurrent = orderedMemberInfo[index];
                }
            }

            var newerCandidates = new List<WorkbookVersionFileInfo>();
            var hasManualReviewIssue = false;
            foreach (var candidate in externalCandidates)
            {
                if (!WorkbookVersionFamilyResolver.TryCompareVersions(newestCurrent, candidate, out var comparison))
                {
                    hasManualReviewIssue = true;
                    continue;
                }

                if (comparison < 0)
                {
                    newerCandidates.Add(candidate);
                }
            }

            if (hasManualReviewIssue)
            {
                AddFamilyReviewItem(CreateAmbiguousFamilyReview(
                    group,
                    orderedMemberInfo,
                    "Additional files were found, but XL Hub could not determine whether they are newer versions."));
                return;
            }

            newerCandidates = newerCandidates
                .OrderBy(candidate => candidate.FileName, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
            if (newerCandidates.Count == 0)
            {
                return;
            }

            AddFamilyReviewItem(CreateAddVersionFamilyReview(group, orderedMemberInfo, newerCandidates));
        }

        private ExternalCandidateAnalysis AnalyzeExternalCandidates(
            WorkbookVersionFileInfo currentInfo,
            IReadOnlyList<WorkbookVersionFileInfo> externalCandidates)
        {
            var analysis = new ExternalCandidateAnalysis();
            if (currentInfo == null || externalCandidates == null || externalCandidates.Count == 0)
            {
                return analysis;
            }

            var newerCandidates = new List<WorkbookVersionFileInfo>();
            foreach (var candidate in externalCandidates)
            {
                if (!WorkbookVersionFamilyResolver.TryCompareVersions(currentInfo, candidate, out var comparison))
                {
                    analysis.HasManualReviewIssue = true;
                    continue;
                }

                if (comparison < 0)
                {
                    newerCandidates.Add(candidate);
                }
            }

            if (newerCandidates.Count == 0)
            {
                return analysis;
            }

            var suggestedCandidate = newerCandidates[0];
            var hasTie = false;
            for (var index = 1; index < newerCandidates.Count; index++)
            {
                if (!WorkbookVersionFamilyResolver.TryCompareVersions(suggestedCandidate, newerCandidates[index], out var comparison))
                {
                    analysis.HasManualReviewIssue = true;
                    return analysis;
                }

                if (comparison < 0)
                {
                    suggestedCandidate = newerCandidates[index];
                    hasTie = false;
                }
                else if (comparison == 0)
                {
                    hasTie = true;
                }
            }

            if (hasTie)
            {
                analysis.HasManualReviewIssue = true;
                return analysis;
            }

            analysis.SuggestedCandidate = suggestedCandidate;
            analysis.HasClearSuggestion = true;
            return analysis;
        }

        private void ApplyUncheckedState(WorkspaceWorkbookItem item)
        {
            if (item == null)
            {
                return;
            }

            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.None;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.ReviewDetailText = string.Empty;
            item.VersionGroupKey = string.Empty;
            item.VersionDisplayName = string.Empty;

            if (item.IsChecked)
            {
                return;
            }

            if (item.WasInWorkspaceOriginally || item.AddedBySuggestion)
            {
                item.ReviewState = WorkspaceWorkbookReviewState.Excluded;
                item.BadgeText = "Excluded";
                item.StatusHint = "This workbook will not be included in the workspace until you save.";
                item.ReviewSummaryText = "This workbook is excluded from the current workspace draft.";
                item.BadgeTone = "Muted";
                return;
            }

            item.ReviewState = WorkspaceWorkbookReviewState.OpenOnly;
            item.BadgeText = "Excluded";
            item.StatusHint = item.IsOpen
                ? "This workbook is currently open in Excel and can be added to the workspace."
                : "This workbook is available to add to the workspace.";
            item.ReviewSummaryText = item.IsOpen
                ? "Check this workbook to include it in the workspace."
                : "This workbook is not part of the workspace.";
            item.BadgeTone = item.IsOpen ? "Info" : "Muted";
        }

        private void ApplyStandardCheckedState(WorkspaceWorkbookItem item)
        {
            if (item == null)
            {
                return;
            }

            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.None;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.ReviewDetailText = string.Empty;
            item.VersionGroupKey = string.Empty;
            item.VersionDisplayName = string.Empty;
            item.ReviewState = WorkspaceWorkbookReviewState.Normal;
            item.BadgeText = item.IsOpen ? "Opening" : "Saved";
            item.StatusHint = item.IsOpen
                ? "This workbook is currently open in Excel."
                : "This workbook is saved in the workspace but is not currently open.";
            item.ReviewSummaryText = item.AddedBySuggestion
                ? "This workbook was added to the workspace draft."
                : item.IsOpen
                    ? "This workbook is currently open."
                    : "This workbook is saved in the workspace.";
            item.BadgeTone = item.AddedBySuggestion ? "Info" : (item.IsOpen ? "Normal" : "Muted");
        }

        private void ApplyUpdateAvailableState(WorkspaceWorkbookItem item, WorkbookVersionFileInfo suggestedCandidate)
        {
            item.ReviewState = WorkspaceWorkbookReviewState.UpdateAvailable;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.ReplaceWithNewer;
            item.SuggestedName = Path.GetFileName(suggestedCandidate.FullPath);
            item.SuggestedFullPath = suggestedCandidate.FullPath;
            item.VersionGroupKey = suggestedCandidate.FamilyKey;
            item.VersionDisplayName = suggestedCandidate.VersionDisplayName;
            item.BadgeText = "Newer";
            item.StatusHint = "A newer workbook version was found in the same folder.";
            item.ReviewSummaryText = $"Newer version available: {Path.GetFileName(suggestedCandidate.FullPath)}";
            item.ReviewDetailText = suggestedCandidate.FullPath;
            item.BadgeTone = "Warning";
        }

        private void ApplyReplacementAvailableState(WorkspaceWorkbookItem item, WorkbookVersionFileInfo suggestedCandidate)
        {
            item.ReviewState = WorkspaceWorkbookReviewState.ReplacementAvailable;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.ReplaceWithNewer;
            item.SuggestedName = Path.GetFileName(suggestedCandidate.FullPath);
            item.SuggestedFullPath = suggestedCandidate.FullPath;
            item.VersionGroupKey = suggestedCandidate.FamilyKey;
            item.VersionDisplayName = suggestedCandidate.VersionDisplayName;
            item.BadgeText = "Newer";
            item.StatusHint = "The saved workbook is missing, but a newer version was found in the same folder.";
            item.ReviewSummaryText = $"Current file is missing. Suggested replacement: {Path.GetFileName(suggestedCandidate.FullPath)}";
            item.ReviewDetailText = suggestedCandidate.FullPath;
            item.BadgeTone = "Warning";
        }

        private void ApplyMissingState(WorkspaceWorkbookItem item)
        {
            item.ReviewState = WorkspaceWorkbookReviewState.Missing;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.RemoveMissing;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.VersionGroupKey = string.Empty;
            item.VersionDisplayName = string.Empty;
            item.BadgeText = "Missing";
            item.StatusHint = "This workbook path no longer exists on disk.";
            item.ReviewSummaryText = "The saved workbook file could not be found.";
            item.ReviewDetailText = item.FullPath;
            item.BadgeTone = "Danger";
        }

        private void ApplyMissingManualReviewState(WorkspaceWorkbookItem item)
        {
            item.ReviewState = WorkspaceWorkbookReviewState.Missing;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.None;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.VersionGroupKey = string.Empty;
            item.VersionDisplayName = string.Empty;
            item.BadgeText = "Missing";
            item.StatusHint = "This workbook is missing, and XL Hub found multiple possible replacements.";
            item.ReviewSummaryText = "The saved workbook file is missing. Review possible replacements manually.";
            item.ReviewDetailText = item.FullPath;
            item.BadgeTone = "Danger";
        }

        private void ApplyAmbiguousUpdateState(WorkspaceWorkbookItem item)
        {
            item.ReviewState = WorkspaceWorkbookReviewState.AmbiguousUpdate;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.ManualReviewOnly;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.BadgeText = "Review";
            item.StatusHint = "Multiple possible newer versions were found, so XL Hub cannot choose one automatically.";
            item.ReviewSummaryText = "Potential newer versions were found, but manual review is required.";
            item.ReviewDetailText = item.FullPath;
            item.BadgeTone = "Warning";
        }

        private void ApplyScanErrorState(WorkspaceWorkbookItem item, string errorMessage)
        {
            if (item == null)
            {
                return;
            }

            item.ReviewState = File.Exists(item.FullPath)
                ? WorkspaceWorkbookReviewState.ScanError
                : WorkspaceWorkbookReviewState.Missing;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.None;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.BadgeText = File.Exists(item.FullPath) ? "Error" : "Missing";
            item.StatusHint = errorMessage ?? "Could not scan this folder for workbook version updates.";
            item.ReviewSummaryText = File.Exists(item.FullPath)
                ? "Could not scan this folder for version updates."
                : "This workbook is missing, and XL Hub could not scan the folder for replacements.";
            item.ReviewDetailText = item.FullPath;
            item.BadgeTone = File.Exists(item.FullPath) ? "Warning" : "Danger";
        }

        private void ApplyPinnedState(WorkspaceWorkbookItem item)
        {
            item.ReviewState = WorkspaceWorkbookReviewState.PinnedVersion;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.None;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.BadgeText = "Saved";
            item.StatusHint = "This workbook version is intentionally kept alongside other versions in the workspace.";
            item.ReviewSummaryText = "This version is intentionally pinned in the workspace.";
            item.ReviewDetailText = item.FullPath;
            item.BadgeTone = item.IsOpen ? "Info" : "Muted";
        }

        private void ApplyPinnedMissingState(WorkspaceWorkbookItem item)
        {
            item.ReviewState = WorkspaceWorkbookReviewState.PinnedMissing;
            item.SuggestedAction = WorkspaceWorkbookSuggestedAction.None;
            item.SuggestedName = string.Empty;
            item.SuggestedFullPath = string.Empty;
            item.BadgeText = "Missing";
            item.StatusHint = "This pinned workbook version is missing from disk.";
            item.ReviewSummaryText = "This pinned version is missing and must be reviewed manually.";
            item.ReviewDetailText = item.FullPath;
            item.BadgeTone = "Danger";
        }

        private WorkspaceFamilyReviewItem CreateAddVersionFamilyReview(
            WorkspaceVersionGroupContext group,
            IReadOnlyList<WorkbookVersionFileInfo> currentVersions,
            IReadOnlyList<WorkbookVersionFileInfo> newerCandidates)
        {
            var familyReviewItem = new WorkspaceFamilyReviewItem
            {
                FamilyKey = group.FamilyKey,
                FamilyDisplayName = currentVersions.FirstOrDefault()?.FamilyDisplayName ?? group.FamilyKey,
                BadgeText = "Newer",
                StatusHint = "Additional newer versions were found outside the current workspace draft.",
                BadgeTone = "Info",
                CurrentVersionsText = string.Join(
                    ", ",
                    currentVersions
                        .Select(info => info.VersionDisplayName)
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .OrderBy(value => value, StringComparer.CurrentCultureIgnoreCase)),
                ReviewSummaryText = newerCandidates.Count == 1
                    ? $"One additional version can be added: {newerCandidates[0].VersionDisplayName}"
                    : $"{newerCandidates.Count} additional versions can be added."
            };

            foreach (var candidate in newerCandidates)
            {
                var suggestionItem = new WorkspaceFamilySuggestedVersionItem
                {
                    Name = Path.GetFileName(candidate.FullPath),
                    FullPath = candidate.FullPath,
                    VersionLabel = candidate.VersionDisplayName,
                    SummaryText = $"Add {Path.GetFileName(candidate.FullPath)} to this workspace."
                };
                suggestionItem.AddSuggestedVersionCommand = new RelayCommand(
                    _ => AddSuggestedFamilyVersion(suggestionItem),
                    _ => true);
                familyReviewItem.SuggestedVersions.Add(suggestionItem);
            }

            return familyReviewItem;
        }

        private WorkspaceFamilyReviewItem CreateAmbiguousFamilyReview(
            WorkspaceVersionGroupContext group,
            IReadOnlyList<WorkbookVersionFileInfo> currentVersions,
            string detailText)
        {
            return new WorkspaceFamilyReviewItem
            {
                FamilyKey = group.FamilyKey,
                FamilyDisplayName = currentVersions.FirstOrDefault()?.FamilyDisplayName ?? group.FamilyKey,
                BadgeText = "Review",
                StatusHint = detailText,
                BadgeTone = "Warning",
                CurrentVersionsText = string.Join(
                    ", ",
                    currentVersions
                        .Select(info => info.VersionDisplayName)
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .OrderBy(value => value, StringComparer.CurrentCultureIgnoreCase)),
                ReviewSummaryText = detailText
            };
        }

        private WorkspaceFamilyReviewItem CreateScanErrorFamilyReview(
            WorkspaceVersionGroupContext group,
            string familyDisplayName,
            string detailText)
        {
            return new WorkspaceFamilyReviewItem
            {
                FamilyKey = group.FamilyKey,
                FamilyDisplayName = string.IsNullOrWhiteSpace(familyDisplayName)
                    ? group.FamilyKey
                    : familyDisplayName,
                BadgeText = "Error",
                StatusHint = detailText,
                BadgeTone = "Warning",
                CurrentVersionsText = string.Empty,
                ReviewSummaryText = detailText
            };
        }

        private void AddFamilyReviewItem(WorkspaceFamilyReviewItem item)
        {
            if (item == null)
            {
                return;
            }

            FamilyReviewItems.Add(item);
        }

        private void UpdateWorkspaceReviewSummary()
        {
            var directUpdateCount = EditableWorkbooks.Count(item =>
                item.IsChecked &&
                item.SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer);
            var missingCount = EditableWorkbooks.Count(item =>
                item.IsChecked &&
                (item.ReviewState == WorkspaceWorkbookReviewState.Missing ||
                 item.ReviewState == WorkspaceWorkbookReviewState.PinnedMissing));
            var addVersionFamilyCount = FamilyReviewItems.Count(item => item.SuggestedVersions.Count > 0);
            var manualReviewCount = EditableWorkbooks.Count(item =>
                    item.IsChecked &&
                    (item.ReviewState == WorkspaceWorkbookReviewState.AmbiguousUpdate ||
                     item.ReviewState == WorkspaceWorkbookReviewState.ScanError))
                + FamilyReviewItems.Count(item =>
                    item.SuggestedVersions.Count == 0 &&
                    (string.Equals(item.BadgeText, "Review", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(item.BadgeText, "Error", StringComparison.OrdinalIgnoreCase)));

            var summary = new WorkspaceReviewSummary(
                directUpdateCount,
                missingCount,
                addVersionFamilyCount,
                manualReviewCount);
            WorkspaceReviewSummaryText = summary.SummaryText;
        }

        private void UpdateSelectedWorkspaceListSummaryFromDraft()
        {
            if (SelectedWorkspace == null)
            {
                return;
            }

            var directUpdateCount = EditableWorkbooks.Count(item =>
                item.IsChecked &&
                item.SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer);
            var missingCount = EditableWorkbooks.Count(item =>
                item.IsChecked &&
                (item.ReviewState == WorkspaceWorkbookReviewState.Missing ||
                 item.ReviewState == WorkspaceWorkbookReviewState.PinnedMissing));
            var addVersionFamilyCount = FamilyReviewItems.Count(item => item.SuggestedVersions.Count > 0);
            var manualReviewCount = EditableWorkbooks.Count(item =>
                    item.IsChecked &&
                    (item.ReviewState == WorkspaceWorkbookReviewState.AmbiguousUpdate ||
                     item.ReviewState == WorkspaceWorkbookReviewState.ScanError))
                + FamilyReviewItems.Count(item =>
                    item.SuggestedVersions.Count == 0 &&
                    (string.Equals(item.BadgeText, "Review", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(item.BadgeText, "Error", StringComparison.OrdinalIgnoreCase)));
            SelectedWorkspace.ApplySummary(new WorkspaceReviewSummary(
                directUpdateCount,
                missingCount,
                addVersionFamilyCount,
                manualReviewCount));
        }

        private WorkspaceReviewSummary AnalyzeWorkspaceSummary(WorkspaceEntry entry)
        {
            if (entry?.Workbooks == null || entry.Workbooks.Count == 0)
            {
                return WorkspaceReviewSummary.Empty;
            }

            var tempItems = entry.Workbooks
                .Select(workbook => CreateWorkspaceWorkbookItem(
                    workbook.Name,
                    workbook.FullPath,
                    isChecked: true,
                    wasInWorkspaceOriginally: true,
                    addedBySuggestion: false,
                    isOpen: false))
                .ToList();

            var tempFamilyReviewItems = AnalyzeWorkspaceSummaryInternal(tempItems);
            var directUpdateCount = tempItems.Count(item =>
                item.IsChecked &&
                item.SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer);
            var missingCount = tempItems.Count(item =>
                item.IsChecked &&
                (item.ReviewState == WorkspaceWorkbookReviewState.Missing ||
                 item.ReviewState == WorkspaceWorkbookReviewState.PinnedMissing));
            var addVersionFamilyCount = tempFamilyReviewItems.Count(item => item.SuggestedVersions.Count > 0);
            var manualReviewCount = tempItems.Count(item =>
                    item.IsChecked &&
                    (item.ReviewState == WorkspaceWorkbookReviewState.AmbiguousUpdate ||
                     item.ReviewState == WorkspaceWorkbookReviewState.ScanError))
                + tempFamilyReviewItems.Count(item =>
                    item.SuggestedVersions.Count == 0 &&
                    (string.Equals(item.BadgeText, "Review", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(item.BadgeText, "Error", StringComparison.OrdinalIgnoreCase)));
            return new WorkspaceReviewSummary(
                directUpdateCount,
                missingCount,
                addVersionFamilyCount,
                manualReviewCount);
        }

        private List<WorkspaceFamilyReviewItem> AnalyzeWorkspaceSummaryInternal(
            IReadOnlyList<WorkspaceWorkbookItem> tempItems)
        {
            foreach (var item in tempItems ?? Array.Empty<WorkspaceWorkbookItem>())
            {
                ApplyUncheckedState(item);
            }

            var checkedItems = (tempItems ?? Array.Empty<WorkspaceWorkbookItem>())
                .Where(item => item.IsChecked && HasWorkspacePath(item.FullPath))
                .ToList();
            var groupedItems = new HashSet<WorkspaceWorkbookItem>();
            var groups = new Dictionary<string, WorkspaceVersionGroupContext>(StringComparer.OrdinalIgnoreCase);

            foreach (var item in checkedItems)
            {
                if (!WorkbookVersionFamilyResolver.TryParseFile(item.FullPath, out var fileInfo))
                {
                    continue;
                }

                groupedItems.Add(item);
                if (!groups.TryGetValue(fileInfo.FamilyKey, out var groupContext))
                {
                    groupContext = new WorkspaceVersionGroupContext(fileInfo.FamilyKey, fileInfo.DirectoryPath, fileInfo.Extension);
                    groups[fileInfo.FamilyKey] = groupContext;
                }

                groupContext.Items.Add(item);
                groupContext.FileInfoByItem[item] = fileInfo;
            }

            var familyReviewItems = new List<WorkspaceFamilyReviewItem>();
            foreach (var group in groups.Values)
            {
                if (!TryScanGroupCandidates(group, out var siblingCandidates, out var scanErrorMessage))
                {
                    foreach (var item in group.Items)
                    {
                        ApplyScanErrorState(item, scanErrorMessage);
                    }

                    familyReviewItems.Add(CreateScanErrorFamilyReview(
                        group,
                        group.FileInfoByItem.Values.FirstOrDefault()?.FamilyDisplayName,
                        scanErrorMessage));
                    continue;
                }

                var checkedPaths = new HashSet<string>(
                    group.Items
                        .Where(item => HasWorkspacePath(item.FullPath))
                        .Select(item => NormalizePath(item.FullPath)),
                    StringComparer.OrdinalIgnoreCase);
                var externalCandidates = siblingCandidates
                    .Where(candidate => !checkedPaths.Contains(candidate.NormalizedFullPath))
                    .ToList();

                if (group.Items.Count == 1)
                {
                    AnalyzeSingleReferenceGroup(group, externalCandidates);
                    continue;
                }

                foreach (var item in group.Items)
                {
                    if (File.Exists(item.FullPath))
                    {
                        ApplyPinnedState(item);
                    }
                    else
                    {
                        ApplyPinnedMissingState(item);
                    }
                }

                var orderedMemberInfo = group.Items
                    .Select(item => group.FileInfoByItem[item])
                    .ToList();
                var comparableKinds = orderedMemberInfo
                    .Select(info => info.VersionKind)
                    .Distinct()
                    .ToList();
                if (comparableKinds.Count != 1)
                {
                    familyReviewItems.Add(CreateAmbiguousFamilyReview(
                        group,
                        orderedMemberInfo,
                        "Multiple version styles exist in this workspace family. Review manually before adding newer files."));
                    continue;
                }

                var newestCurrent = orderedMemberInfo[0];
                for (var index = 1; index < orderedMemberInfo.Count; index++)
                {
                    if (!WorkbookVersionFamilyResolver.TryCompareVersions(newestCurrent, orderedMemberInfo[index], out var comparison))
                    {
                        familyReviewItems.Add(CreateAmbiguousFamilyReview(
                            group,
                            orderedMemberInfo,
                            "Could not compare all versions in this workspace family."));
                        newestCurrent = null;
                        break;
                    }

                    if (comparison < 0)
                    {
                        newestCurrent = orderedMemberInfo[index];
                    }
                }

                if (newestCurrent == null)
                {
                    continue;
                }

                var newerCandidates = new List<WorkbookVersionFileInfo>();
                var hasManualReviewIssue = false;
                foreach (var candidate in externalCandidates)
                {
                    if (!WorkbookVersionFamilyResolver.TryCompareVersions(newestCurrent, candidate, out var comparison))
                    {
                        hasManualReviewIssue = true;
                        continue;
                    }

                    if (comparison < 0)
                    {
                        newerCandidates.Add(candidate);
                    }
                }

                if (hasManualReviewIssue)
                {
                    familyReviewItems.Add(CreateAmbiguousFamilyReview(
                        group,
                        orderedMemberInfo,
                        "Additional files were found, but XL Hub could not determine whether they are newer versions."));
                    continue;
                }

                newerCandidates = newerCandidates
                    .OrderBy(candidate => candidate.FileName, StringComparer.CurrentCultureIgnoreCase)
                    .ToList();
                if (newerCandidates.Count > 0)
                {
                    familyReviewItems.Add(CreateAddVersionFamilyReview(group, orderedMemberInfo, newerCandidates));
                }
            }

            foreach (var item in checkedItems.Where(item => !groupedItems.Contains(item)))
            {
                ApplyStandardCheckedState(item);
            }

            return familyReviewItems;
        }

        private void UseSuggestedVersion(WorkspaceWorkbookItem item)
        {
            if (item == null ||
                !item.CanUseSuggestedVersion)
            {
                return;
            }

            item.Name = string.IsNullOrWhiteSpace(item.SuggestedName)
                ? Path.GetFileName(item.SuggestedFullPath)
                : item.SuggestedName;
            item.FullPath = item.SuggestedFullPath;
            item.IsChecked = true;
            RefreshEditableWorkbookState();
        }

        private void AddSuggestedFamilyVersion(WorkspaceFamilySuggestedVersionItem suggestionItem)
        {
            if (suggestionItem == null || !HasWorkspacePath(suggestionItem.FullPath))
            {
                return;
            }

            var normalizedPath = NormalizePath(suggestionItem.FullPath);
            var existingItem = EditableWorkbooks.FirstOrDefault(item =>
                string.Equals(NormalizePath(item.FullPath), normalizedPath, StringComparison.OrdinalIgnoreCase));
            if (existingItem != null)
            {
                existingItem.IsChecked = true;
                existingItem.Name = Path.GetFileName(suggestionItem.FullPath);
                existingItem.FullPath = suggestionItem.FullPath;
                RefreshEditableWorkbookState();
                return;
            }

            var openWorkbooks = GetOpenWorkbookLookup();
            var addedItem = CreateWorkspaceWorkbookItem(
                Path.GetFileName(suggestionItem.FullPath),
                suggestionItem.FullPath,
                isChecked: true,
                wasInWorkspaceOriginally: false,
                addedBySuggestion: true,
                isOpen: openWorkbooks.ContainsKey(normalizedPath));
            EditableWorkbooks.Add(addedItem);
            addedItem.PropertyChanged += EditableWorkbookItem_PropertyChanged;
            RefreshEditableWorkbookState();
        }

        private void OpenSingleWorkspaceWorkbook(WorkspaceWorkbookItem item)
        {
            if (item == null || !item.CanOpenWorkspaceWorkbook)
            {
                return;
            }

            var normalizedPath = NormalizePath(item.FullPath);
            if (string.IsNullOrWhiteSpace(normalizedPath))
            {
                return;
            }

            var openWorkbooks = GetOpenWorkbookLookup();
            if (openWorkbooks.TryGetValue(normalizedPath, out var openWorkbook) &&
                !string.IsNullOrWhiteSpace(openWorkbook?.Key))
            {
                _excelService.ActivateWorkbook(openWorkbook.Key);
                WorkspaceOpened?.Invoke(this, EventArgs.Empty);
                return;
            }

            _excelService.OpenWorkbookByPath(item.FullPath);
            WorkspaceOpened?.Invoke(this, EventArgs.Empty);
        }

        private void CloseSingleWorkspaceWorkbook(WorkspaceWorkbookItem item)
        {
            if (item == null || !item.CanCloseWorkspaceWorkbook)
            {
                return;
            }

            var normalizedPath = NormalizePath(item.FullPath);
            if (string.IsNullOrWhiteSpace(normalizedPath))
            {
                return;
            }

            var openWorkbooks = GetOpenWorkbookLookup();
            if (openWorkbooks.TryGetValue(normalizedPath, out var openWorkbook) &&
                !string.IsNullOrWhiteSpace(openWorkbook?.Key))
            {
                _excelService.CloseWorkbook(openWorkbook.Key);
            }
        }

        private void RevealWorkspaceWorkbookInExplorer(WorkspaceWorkbookItem item)
        {
            if (item == null || !item.CanRevealInFileExplorer)
            {
                return;
            }

            try
            {
                Process.Start("explorer.exe", "/select,\"" + item.FullPath + "\"");
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(RevealWorkspaceWorkbookInExplorer), exception);
                MessageBox.Show(
                    "Could not reveal this workbook in File Explorer right now.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        private void OpenSelectedWorkspace()
        {
            var selected = SelectedWorkspace;
            if (selected == null)
            {
                return;
            }

            RefreshEditableWorkbookState();

            var directReviewItems = BuildOpenReviewItems();
            WorkspaceOpenReviewDecision decision = WorkspaceOpenReviewDecision.KeepCurrentWorkspace;
            var showedReviewDialog = false;

            if (directReviewItems.Count > 0)
            {
                showedReviewDialog = true;
                decision = ShowOpenReviewDialog(directReviewItems);
                if (decision == WorkspaceOpenReviewDecision.Cancel)
                {
                    return;
                }

                if (decision == WorkspaceOpenReviewDecision.ApplySuggestedChanges)
                {
                    ApplyAllDirectSuggestions();
                }
            }

            var draftWorkspaceEntry = BuildWorkspaceEntryFromDraft(selected.Entry);
            if (draftWorkspaceEntry.Workbooks.Count == 0)
            {
                MessageBox.Show(
                    "No workbook is currently included in this workspace draft.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

                if (decision == WorkspaceOpenReviewDecision.ApplySuggestedChanges)
                {
                    try
                    {
                        _suppressNextStoreRefresh = true;
                        _workspaceStoreService.Save(draftWorkspaceEntry);
                        RefreshWorkspaceList(draftWorkspaceEntry.Id);
                    }
                    catch (Exception exception)
                    {
                    ExcelInteropTrace.TraceComError(nameof(OpenSelectedWorkspace), exception);
                    MessageBox.Show(
                        "Could not save the updated workspace before opening it.",
                        "XL Hub",
                            MessageBoxButton.OK,
                            MessageBoxImage.Error);
                        return;
                    }
                    finally
                    {
                        _suppressNextStoreRefresh = false;
                    }
                }

            OpenWorkspaceEntry(draftWorkspaceEntry, suppressMissingWarning: showedReviewDialog);
        }

        private void OpenWorkspaceEntry(WorkspaceEntry entry, bool suppressMissingWarning)
        {
            var workspaceRefs = entry?.Workbooks ?? new List<WorkspaceWorkbookRef>();
            var missing = workspaceRefs
                .Where(item => !File.Exists(item.FullPath))
                .Select(item => $"  {item.Name}")
                .ToList();

            if (missing.Count > 0 && !suppressMissingWarning)
            {
                MessageBox.Show(
                    "The following files could not be found:\n" + string.Join("\n", missing),
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }

            var openPaths = new HashSet<string>(
                (_excelService.GetAllWorkbooks() ?? Array.Empty<WorkbookItem>())
                    .Where(item => HasWorkspacePath(item?.FullPath))
                    .Select(item => NormalizePath(item.FullPath)),
                StringComparer.OrdinalIgnoreCase);

            var workbooksToOpen = workspaceRefs
                .Where(item => HasWorkspacePath(item.FullPath) && File.Exists(item.FullPath))
                .GroupBy(item => NormalizePath(item.FullPath), StringComparer.OrdinalIgnoreCase)
                .Select(group => group.First())
                .Where(item => !openPaths.Contains(NormalizePath(item.FullPath)))
                .ToList();

            if (workbooksToOpen.Count == 0)
            {
                if (missing.Count == 0)
                {
                    MessageBox.Show(
                        "All workbooks in this workspace are already open.",
                        "XL Hub",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }
                else if (!suppressMissingWarning)
                {
                    MessageBox.Show(
                        "No available workbook files could be opened from this workspace.",
                        "XL Hub",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }

                return;
            }

            foreach (var workbook in workbooksToOpen)
            {
                _excelService.OpenWorkbookByPath(workbook.FullPath);
            }

            WorkspaceOpened?.Invoke(this, EventArgs.Empty);
        }

        private List<WorkspaceOpenReviewItem> BuildOpenReviewItems()
        {
            return EditableWorkbooks
                .Where(item => item.IsChecked &&
                    (item.SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer ||
                     item.SuggestedAction == WorkspaceWorkbookSuggestedAction.RemoveMissing))
                .Select(item => new WorkspaceOpenReviewItem
                {
                    Name = item.Name,
                    ActionText = item.SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer
                        ? "Replace with newer version"
                        : "Remove missing workbook",
                    CurrentPath = item.FullPath,
                    SuggestedPath = item.SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer
                        ? item.SuggestedFullPath
                        : string.Empty,
                    DetailText = item.ReviewSummaryText
                })
                .ToList();
        }

        private WorkspaceOpenReviewDecision ShowOpenReviewDialog(IReadOnlyList<WorkspaceOpenReviewItem> reviewItems)
        {
            var dialog = new WorkspaceOpenReviewDialog(
                SelectedWorkspace?.Name ?? "Workspace",
                reviewItems ?? Array.Empty<WorkspaceOpenReviewItem>());
            var ownerHandle = _excelService.GetActiveWindowHandle();
            if (ownerHandle.HasValue)
            {
                new WindowInteropHelper(dialog).Owner = new IntPtr(ownerHandle.Value);
            }

            dialog.ShowDialog();
            return dialog.Decision;
        }

        private void ApplyAllDirectSuggestions()
        {
            foreach (var item in EditableWorkbooks.ToList())
            {
                if (!item.IsChecked)
                {
                    continue;
                }

                if (item.SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer &&
                    HasWorkspacePath(item.SuggestedFullPath))
                {
                    item.Name = string.IsNullOrWhiteSpace(item.SuggestedName)
                        ? Path.GetFileName(item.SuggestedFullPath)
                        : item.SuggestedName;
                    item.FullPath = item.SuggestedFullPath;
                    continue;
                }

                if (item.SuggestedAction == WorkspaceWorkbookSuggestedAction.RemoveMissing)
                {
                    item.IsChecked = false;
                }
            }

            RefreshEditableWorkbookState();
        }

        private WorkspaceEntry BuildWorkspaceEntryFromDraft(WorkspaceEntry source)
        {
            var checkedWorkbooks = EditableWorkbooks
                .Where(item => item.IsChecked && HasWorkspacePath(item.FullPath))
                .GroupBy(item => NormalizePath(item.FullPath), StringComparer.OrdinalIgnoreCase)
                .Select(group => group.First())
                .Select(item => new WorkspaceWorkbookRef
                {
                    Name = item.Name,
                    FullPath = item.FullPath
                })
                .ToList();

            return new WorkspaceEntry
            {
                Id = source?.Id ?? Guid.NewGuid().ToString(),
                Name = WorkspaceName?.Trim() ?? string.Empty,
                CreatedAtUtc = source?.CreatedAtUtc,
                Workbooks = checkedWorkbooks
            };
        }

        private void SaveSelectedWorkspace()
        {
            var selected = SelectedWorkspace;
            if (selected == null)
            {
                return;
            }

            var newName = WorkspaceName?.Trim();
            if (string.IsNullOrEmpty(newName))
            {
                MessageBox.Show(
                    "Enter a name for this workspace.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            var draftEntry = BuildWorkspaceEntryFromDraft(selected.Entry);
            if (draftEntry.Workbooks.Count == 0)
            {
                MessageBox.Show(
                    "Select at least one workbook to include in the workspace.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            try
            {
                _suppressNextStoreRefresh = true;
                _workspaceStoreService.Save(draftEntry);
                RefreshWorkspaceList(draftEntry.Id);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SaveSelectedWorkspace), exception);
                MessageBox.Show(
                    "Could not save this workspace right now.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                _suppressNextStoreRefresh = false;
            }
        }

        private void DeleteSelectedWorkspace()
        {
            var selected = SelectedWorkspace;
            if (selected == null)
            {
                return;
            }

            var result = MessageBox.Show(
                $"Delete workspace \"{selected.Name}\"?",
                "XL Hub",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result != MessageBoxResult.Yes)
            {
                return;
            }

            try
            {
                _suppressNextStoreRefresh = true;
                _workspaceStoreService.Delete(selected.Id);
                RefreshWorkspaceList(selectedId: null);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(DeleteSelectedWorkspace), exception);
                MessageBox.Show(
                    "Could not delete this workspace right now.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                _suppressNextStoreRefresh = false;
            }
        }

        private void ClearDetail()
        {
            WorkspaceName = string.Empty;
            WorkspaceReviewSummaryText = string.Empty;
            FamilyReviewItems.Clear();
            OnPropertyChanged(nameof(HasFamilyReviewItems));
            ReplaceEditableWorkbooks(Array.Empty<WorkspaceWorkbookItem>());
        }

        private void OnWorkbookCatalogChanged(object sender, EventArgs e)
        {
            if (_disposed)
            {
                return;
            }

            RunOnDispatcher(() =>
            {
                if (_disposed)
                {
                    return;
                }

                if (SelectedWorkspace == null)
                {
                    RaiseWorkspaceListCommandStateChanged();
                    return;
                }

                RefreshEditableWorkbookState();
            });
        }

        private void OnWorkspaceStoreChanged(object sender, EventArgs e)
        {
            if (_disposed || _suppressNextStoreRefresh)
            {
                return;
            }

            var selectedId = SelectedWorkspace?.Id;
            RunOnDispatcher(() => RefreshWorkspaceList(selectedId));
        }

        private void RaiseCommandStateChanged()
        {
            OpenSelectedWorkspaceCommand.RaiseCanExecuteChanged();
            SaveSelectedWorkspaceCommand.RaiseCanExecuteChanged();
            DeleteSelectedWorkspaceCommand.RaiseCanExecuteChanged();
            RaiseWorkspaceListCommandStateChanged();

            foreach (var item in EditableWorkbooks)
            {
                item.UseSuggestedVersionCommand?.RaiseCanExecuteChanged();
                item.OpenWorkspaceWorkbookCommand?.RaiseCanExecuteChanged();
                item.CloseWorkspaceWorkbookCommand?.RaiseCanExecuteChanged();
                item.RevealInFileExplorerCommand?.RaiseCanExecuteChanged();
            }

            foreach (var familyItem in FamilyReviewItems)
            {
                foreach (var suggestion in familyItem.SuggestedVersions)
                {
                    suggestion.AddSuggestedVersionCommand?.RaiseCanExecuteChanged();
                }
            }
        }

        private void RaiseWorkspaceListCommandStateChanged()
        {
            foreach (var workspace in Workspaces)
            {
                workspace.CloseWorkspaceWorkbooksCommand?.RaiseCanExecuteChanged();
            }
        }

        private List<string> GetOpenWorkspaceWorkbookKeys(WorkspaceListItem item)
        {
            if (item?.Workbooks == null || item.Workbooks.Count == 0)
            {
                return new List<string>();
            }

            var workspacePaths = new HashSet<string>(
                item.Workbooks
                    .Where(workbook => HasWorkspacePath(workbook?.FullPath))
                    .Select(workbook => NormalizePath(workbook.FullPath)),
                StringComparer.OrdinalIgnoreCase);
            if (workspacePaths.Count == 0)
            {
                return new List<string>();
            }

            return (_excelService.GetAllWorkbooks() ?? Array.Empty<WorkbookItem>())
                .Where(workbook =>
                    HasWorkspacePath(workbook?.FullPath) &&
                    !string.IsNullOrWhiteSpace(workbook.Key) &&
                    workspacePaths.Contains(NormalizePath(workbook.FullPath)))
                .Select(workbook => workbook.Key)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private IReadOnlyDictionary<string, WorkbookItem> GetOpenWorkbookLookup()
        {
            return (_excelService.GetAllWorkbooks() ?? Array.Empty<WorkbookItem>())
                .Where(item => HasWorkspacePath(item?.FullPath))
                .GroupBy(item => NormalizePath(item.FullPath), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => group.First(),
                    StringComparer.OrdinalIgnoreCase);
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

        private static bool HasWorkspacePath(string fullPath)
        {
            return !string.IsNullOrWhiteSpace(fullPath) &&
                   Path.IsPathRooted(fullPath);
        }

        private static string NormalizePath(string fullPath)
        {
            return WorkbookVersionFamilyResolver.NormalizePath(fullPath);
        }

        internal sealed class WorkspaceListItem : BaseViewModel
        {
            private string _reviewSummaryText = string.Empty;

            public WorkspaceListItem(
                WorkspaceEntry entry,
                Action<WorkspaceListItem> openAction,
                Action<WorkspaceListItem> deleteAction,
                Action<WorkspaceListItem> closeWorkbooksAction,
                Predicate<WorkspaceListItem> canCloseWorkbooks)
            {
                Entry = entry ?? new WorkspaceEntry();
                OpenCommand = new RelayCommand(_ => openAction?.Invoke(this));
                DeleteCommand = new RelayCommand(_ => deleteAction?.Invoke(this));
                CloseWorkspaceWorkbooksCommand = new RelayCommand(
                    _ => closeWorkbooksAction?.Invoke(this),
                    _ => canCloseWorkbooks?.Invoke(this) ?? false);
            }

            public WorkspaceEntry Entry { get; }

            public ICommand OpenCommand { get; }

            public ICommand DeleteCommand { get; }

            public RelayCommand CloseWorkspaceWorkbooksCommand { get; }

            public string Id => Entry.Id;

            public string Name => Entry.Name;

            public IReadOnlyList<WorkspaceWorkbookRef> Workbooks => Entry.Workbooks ?? new List<WorkspaceWorkbookRef>();

            public string WorkbookCountText => string.Format("{0} workbook(s)", Workbooks.Count);

            public string ReviewSummaryText
            {
                get => _reviewSummaryText;
                private set
                {
                    if (SetProperty(ref _reviewSummaryText, value ?? string.Empty))
                    {
                        OnPropertyChanged(nameof(HasReviewAlerts));
                    }
                }
            }

            public bool HasReviewAlerts => !string.IsNullOrWhiteSpace(ReviewSummaryText);

            internal void ApplySummary(WorkspaceReviewSummary summary)
            {
                ReviewSummaryText = summary?.SummaryText ?? string.Empty;
            }
        }

        internal sealed class WorkspaceWorkbookItem : BaseViewModel
        {
            private string _name = string.Empty;
            private string _fullPath = string.Empty;
            private bool _isOpen;
            private bool _isChecked;
            private WorkspaceWorkbookReviewState _reviewState;
            private WorkspaceWorkbookSuggestedAction _suggestedAction;
            private string _suggestedName = string.Empty;
            private string _suggestedFullPath = string.Empty;
            private string _badgeText = string.Empty;
            private string _statusHint = string.Empty;
            private string _reviewSummaryText = string.Empty;
            private string _reviewDetailText = string.Empty;
            private string _badgeTone = "Muted";
            private string _versionGroupKey = string.Empty;
            private string _versionDisplayName = string.Empty;

            public string OriginalName { get; set; } = string.Empty;

            public string OriginalFullPath { get; set; } = string.Empty;

            public bool WasInWorkspaceOriginally { get; set; }

            public bool AddedBySuggestion { get; set; }

            public RelayCommand UseSuggestedVersionCommand { get; set; }

            public RelayCommand OpenWorkspaceWorkbookCommand { get; set; }

            public RelayCommand CloseWorkspaceWorkbookCommand { get; set; }

            public RelayCommand RevealInFileExplorerCommand { get; set; }

            public string Name
            {
                get => _name;
                set => SetProperty(ref _name, value ?? string.Empty);
            }

            public string FullPath
            {
                get => _fullPath;
                set
                {
                    if (SetProperty(ref _fullPath, value ?? string.Empty))
                    {
                        OnPropertyChanged(nameof(HasPendingWorkspaceChange));
                        OnPropertyChanged(nameof(CanOpenWorkspaceWorkbook));
                        OnPropertyChanged(nameof(CanRevealInFileExplorer));
                    }
                }
            }

            public bool IsOpen
            {
                get => _isOpen;
                set
                {
                    if (SetProperty(ref _isOpen, value))
                    {
                        OnPropertyChanged(nameof(CanCloseWorkspaceWorkbook));
                    }
                }
            }

            public bool IsChecked
            {
                get => _isChecked;
                set
                {
                    if (SetProperty(ref _isChecked, value))
                    {
                        OnPropertyChanged(nameof(HasPendingWorkspaceChange));
                        OnPropertyChanged(nameof(CanOpenWorkspaceWorkbook));
                    }
                }
            }

            public WorkspaceWorkbookReviewState ReviewState
            {
                get => _reviewState;
                set => SetProperty(ref _reviewState, value);
            }

            public WorkspaceWorkbookSuggestedAction SuggestedAction
            {
                get => _suggestedAction;
                set
                {
                    if (SetProperty(ref _suggestedAction, value))
                    {
                        OnPropertyChanged(nameof(CanUseSuggestedVersion));
                    }
                }
            }

            public string SuggestedName
            {
                get => _suggestedName;
                set
                {
                    if (SetProperty(ref _suggestedName, value ?? string.Empty))
                    {
                        OnPropertyChanged(nameof(CanUseSuggestedVersion));
                    }
                }
            }

            public string SuggestedFullPath
            {
                get => _suggestedFullPath;
                set
                {
                    if (SetProperty(ref _suggestedFullPath, value ?? string.Empty))
                    {
                        OnPropertyChanged(nameof(CanUseSuggestedVersion));
                    }
                }
            }

            public string BadgeText
            {
                get => _badgeText;
                set
                {
                    SetProperty(ref _badgeText, value ?? string.Empty);
                }
            }

            public string StatusHint
            {
                get => _statusHint;
                set => SetProperty(ref _statusHint, value ?? string.Empty);
            }

            public string ReviewSummaryText
            {
                get => _reviewSummaryText;
                set => SetProperty(ref _reviewSummaryText, value ?? string.Empty);
            }

            public string ReviewDetailText
            {
                get => _reviewDetailText;
                set => SetProperty(ref _reviewDetailText, value ?? string.Empty);
            }

            public string BadgeTone
            {
                get => _badgeTone;
                set => SetProperty(ref _badgeTone, value ?? "Muted");
            }

            public string VersionGroupKey
            {
                get => _versionGroupKey;
                set => SetProperty(ref _versionGroupKey, value ?? string.Empty);
            }

            public string VersionDisplayName
            {
                get => _versionDisplayName;
                set => SetProperty(ref _versionDisplayName, value ?? string.Empty);
            }

            public bool CanUseSuggestedVersion =>
                IsChecked &&
                SuggestedAction == WorkspaceWorkbookSuggestedAction.ReplaceWithNewer &&
                HasWorkspacePath(SuggestedFullPath);

            public bool CanOpenWorkspaceWorkbook =>
                IsChecked &&
                HasWorkspacePath(FullPath) &&
                File.Exists(FullPath);

            public bool CanCloseWorkspaceWorkbook =>
                IsOpen &&
                HasWorkspacePath(FullPath);

            public bool CanRevealInFileExplorer =>
                HasWorkspacePath(FullPath) &&
                File.Exists(FullPath);

            public bool HasPendingWorkspaceChange =>
                (WasInWorkspaceOriginally &&
                 (!string.Equals(Name, OriginalName, StringComparison.Ordinal) ||
                  !string.Equals(NormalizePath(FullPath), NormalizePath(OriginalFullPath), StringComparison.OrdinalIgnoreCase) ||
                  !IsChecked)) ||
                (!WasInWorkspaceOriginally && IsChecked);
        }

        internal sealed class WorkspaceFamilyReviewItem : BaseViewModel
        {
            private string _familyDisplayName = string.Empty;
            private string _badgeText = string.Empty;
            private string _statusHint = string.Empty;
            private string _badgeTone = "Info";
            private string _currentVersionsText = string.Empty;
            private string _reviewSummaryText = string.Empty;

            public WorkspaceFamilyReviewItem()
            {
                SuggestedVersions = new ObservableCollection<WorkspaceFamilySuggestedVersionItem>();
            }

            public string FamilyKey { get; set; } = string.Empty;

            public ObservableCollection<WorkspaceFamilySuggestedVersionItem> SuggestedVersions { get; }

            public string FamilyDisplayName
            {
                get => _familyDisplayName;
                set => SetProperty(ref _familyDisplayName, value ?? string.Empty);
            }

            public string BadgeText
            {
                get => _badgeText;
                set => SetProperty(ref _badgeText, value ?? string.Empty);
            }

            public string StatusHint
            {
                get => _statusHint;
                set => SetProperty(ref _statusHint, value ?? string.Empty);
            }

            public string BadgeTone
            {
                get => _badgeTone;
                set => SetProperty(ref _badgeTone, value ?? "Info");
            }

            public string CurrentVersionsText
            {
                get => _currentVersionsText;
                set => SetProperty(ref _currentVersionsText, value ?? string.Empty);
            }

            public string ReviewSummaryText
            {
                get => _reviewSummaryText;
                set => SetProperty(ref _reviewSummaryText, value ?? string.Empty);
            }
        }

        internal sealed class WorkspaceFamilySuggestedVersionItem : BaseViewModel
        {
            public string Name { get; set; } = string.Empty;

            public string FullPath { get; set; } = string.Empty;

            public string VersionLabel { get; set; } = string.Empty;

            public string SummaryText { get; set; } = string.Empty;

            public RelayCommand AddSuggestedVersionCommand { get; set; }
        }

        private sealed class WorkspaceVersionGroupContext
        {
            public WorkspaceVersionGroupContext(string familyKey, string directoryPath, string extension)
            {
                FamilyKey = familyKey ?? string.Empty;
                DirectoryPath = directoryPath ?? string.Empty;
                Extension = extension ?? string.Empty;
                Items = new List<WorkspaceWorkbookItem>();
                FileInfoByItem = new Dictionary<WorkspaceWorkbookItem, WorkbookVersionFileInfo>();
            }

            public string FamilyKey { get; }

            public string DirectoryPath { get; }

            public string Extension { get; }

            public List<WorkspaceWorkbookItem> Items { get; }

            public Dictionary<WorkspaceWorkbookItem, WorkbookVersionFileInfo> FileInfoByItem { get; }
        }

        private sealed class ExternalCandidateAnalysis
        {
            public bool HasClearSuggestion { get; set; }

            public bool HasManualReviewIssue { get; set; }

            public WorkbookVersionFileInfo SuggestedCandidate { get; set; }
        }

        internal sealed class WorkspaceReviewSummary
        {
            public static readonly WorkspaceReviewSummary Empty = new WorkspaceReviewSummary(0, 0, 0, 0);

            public WorkspaceReviewSummary(
                int directUpdateCount,
                int missingCount,
                int addVersionFamilyCount,
                int manualReviewCount)
            {
                DirectUpdateCount = Math.Max(0, directUpdateCount);
                MissingCount = Math.Max(0, missingCount);
                AddVersionFamilyCount = Math.Max(0, addVersionFamilyCount);
                ManualReviewCount = Math.Max(0, manualReviewCount);
                SummaryText = BuildSummaryText();
            }

            public int DirectUpdateCount { get; }

            public int MissingCount { get; }

            public int AddVersionFamilyCount { get; }

            public int ManualReviewCount { get; }

            public string SummaryText { get; }

            private string BuildSummaryText()
            {
                var parts = new List<string>();
                if (DirectUpdateCount > 0)
                {
                    parts.Add($"{DirectUpdateCount} update(s)");
                }

                if (MissingCount > 0)
                {
                    parts.Add($"{MissingCount} missing");
                }

                if (AddVersionFamilyCount > 0)
                {
                    parts.Add($"{AddVersionFamilyCount} newer version group(s)");
                }

                if (ManualReviewCount > 0)
                {
                    parts.Add($"{ManualReviewCount} manual review");
                }

                return string.Join(" | ", parts);
            }
        }

        internal sealed class WorkspaceOpenReviewItem
        {
            public string Name { get; set; } = string.Empty;

            public string ActionText { get; set; } = string.Empty;

            public string CurrentPath { get; set; } = string.Empty;

            public string SuggestedPath { get; set; } = string.Empty;

            public string DetailText { get; set; } = string.Empty;
        }
    }

    internal enum WorkspaceWorkbookReviewState
    {
        Normal = 0,
        UpdateAvailable = 1,
        ReplacementAvailable = 2,
        Missing = 3,
        AmbiguousUpdate = 4,
        ScanError = 5,
        PinnedVersion = 6,
        PinnedMissing = 7,
        Excluded = 8,
        OpenOnly = 9
    }

    internal enum WorkspaceWorkbookSuggestedAction
    {
        None = 0,
        ReplaceWithNewer = 1,
        RemoveMissing = 2,
        AddNewerVersion = 3,
        ManualReviewOnly = 4
    }
}

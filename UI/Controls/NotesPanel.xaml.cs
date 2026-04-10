using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using XlPilot.Services;
using XlPilot.ViewModels;

namespace XlPilot.UI.Controls
{
    public partial class NotesPanel : UserControl
    {
        private const double MinNotesPaneRatio = 0.30;
        private const double MaxNotesPaneRatio = 0.75;

        private int? _windowHandle;
        private bool _isNotesPaneRatioApplied;
        private bool _isApplyingNotesPaneRatio;
        private bool _hasPendingSharedNotesPaneRatio;
        private bool _isUserDraggingNotesPaneRatio;

        public NotesPanel()
        {
            InitializeComponent();
            Loaded += NotesPanel_Loaded;
            Unloaded += NotesPanel_Unloaded;
        }

        internal void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;

            if (IsLoaded)
            {
                ApplySharedNotesPaneRatioIfNeeded();
            }
        }

        internal void ApplySharedNotesPaneRatioIfNeeded()
        {
            if (AddInContext.PaneStateService == null)
            {
                return;
            }

            if (!_isNotesPaneRatioApplied)
            {
                ApplyNotesPaneRatio(AddInContext.PaneStateService.CurrentState.NotesPaneRatio);
                _isNotesPaneRatioApplied = true;
                _hasPendingSharedNotesPaneRatio = false;
                return;
            }

            if (!_hasPendingSharedNotesPaneRatio || !IsCurrentWindowActive())
            {
                return;
            }

            ApplyNotesPaneRatio(AddInContext.PaneStateService.CurrentState.NotesPaneRatio);
            _hasPendingSharedNotesPaneRatio = false;
        }

        private void NotesListBox_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (DataContext is NotesViewModel viewModel &&
                viewModel.GoToSelectedNoteCommand.CanExecute(null))
            {
                viewModel.GoToSelectedNoteCommand.Execute(null);
                e.Handled = true;
            }
        }

        private void NotesListBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter ||
                DataContext is not NotesViewModel viewModel ||
                !viewModel.GoToSelectedNoteCommand.CanExecute(null))
            {
                return;
            }

            viewModel.GoToSelectedNoteCommand.Execute(null);
            e.Handled = true;
        }

        private void NotesPanel_Loaded(object sender, RoutedEventArgs e)
        {
            if (AddInContext.PaneStateService == null)
            {
                return;
            }

            AddInContext.PaneStateService.StateChanged -= PaneStateService_StateChanged;
            AddInContext.PaneStateService.StateChanged += PaneStateService_StateChanged;
            ApplySharedNotesPaneRatioIfNeeded();
        }

        private void NotesPanel_Unloaded(object sender, RoutedEventArgs e)
        {
            if (AddInContext.PaneStateService != null)
            {
                AddInContext.PaneStateService.StateChanged -= PaneStateService_StateChanged;
            }
        }

        private void NotesPaneSplitter_DragStarted(object sender, DragStartedEventArgs e)
        {
            _isUserDraggingNotesPaneRatio = true;
        }

        private void NotesPaneSplitter_DragCompleted(object sender, DragCompletedEventArgs e)
        {
            _isUserDraggingNotesPaneRatio = false;

            if (Mouse.Captured != null)
            {
                Mouse.Capture(null);
            }

            if (_isApplyingNotesPaneRatio)
            {
                return;
            }

            Dispatcher.BeginInvoke(
                new Action(SaveNotesPaneRatio),
                DispatcherPriority.Background);
        }

        private void SaveNotesPaneRatio()
        {
            UpdateLayout();

            var totalWidth = NotesListColumn.ActualWidth + NotesEditorColumn.ActualWidth;
            if (totalWidth <= 0)
            {
                return;
            }

            var ratio = ClampNotesPaneRatio(NotesListColumn.ActualWidth / totalWidth);
            AddInContext.PaneStateService?.UpdateNotesPaneRatio(ratio, _windowHandle);
        }

        private void PaneStateService_StateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (AddInContext.PaneStateService == null ||
                e.ChangeKind != PaneStateChangeKind.NotesPaneRatio ||
                (e.SourceWindowHandle.HasValue &&
                 _windowHandle.HasValue &&
                 e.SourceWindowHandle.Value == _windowHandle.Value))
            {
                return;
            }

            if (_isUserDraggingNotesPaneRatio)
            {
                _hasPendingSharedNotesPaneRatio = true;
                return;
            }

            if (IsCurrentWindowActive())
            {
                _hasPendingSharedNotesPaneRatio = false;
                ApplyNotesPaneRatio(AddInContext.PaneStateService.CurrentState.NotesPaneRatio);
                return;
            }

            _hasPendingSharedNotesPaneRatio = true;
        }

        private void ApplyNotesPaneRatio(double ratio)
        {
            ratio = ClampNotesPaneRatio(ratio);

            _isApplyingNotesPaneRatio = true;
            try
            {
                NotesListColumn.Width = new GridLength(ratio, GridUnitType.Star);
                NotesEditorColumn.Width = new GridLength(1 - ratio, GridUnitType.Star);
            }
            finally
            {
                _isApplyingNotesPaneRatio = false;
            }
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

        private static double ClampNotesPaneRatio(double ratio)
        {
            return Math.Max(MinNotesPaneRatio, Math.Min(MaxNotesPaneRatio, ratio));
        }
    }
}

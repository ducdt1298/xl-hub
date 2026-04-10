using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using XlPilot.Services;

namespace XlPilot.UI.Controls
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

        public MainNavigatorControl()
        {
            InitializeComponent();
        }

        internal void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
            NotesTabPanel?.AttachWindowHandle(windowHandle);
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

            ApplySharedPaneRatioIfNeeded();

            if (!_isSelectedTabApplied)
            {
                ApplySelectedTabIndex(AddInContext.PaneStateService?.CurrentState.SelectedTabIndex ?? 0);
                _isSelectedTabApplied = true;
            }
        }

        private void MainNavigatorControl_Unloaded(object sender, RoutedEventArgs e)
        {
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

            var totalHeight = WorkbookPaneRow.ActualHeight + SheetPaneRow.ActualHeight;
            if (totalHeight <= 0)
            {
                return;
            }

            var ratio = WorkbookPaneRow.ActualHeight / totalHeight;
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

            if (e.ChangeKind == PaneStateChangeKind.SelectedTabIndex)
            {
                ApplySelectedTabIndex(AddInContext.PaneStateService.CurrentState.SelectedTabIndex);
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

            AddInContext.PaneStateService?.UpdateSelectedTabIndex(
                RootTabControl.SelectedIndex,
                _windowHandle);
        }

        private void ApplyPaneRatio(double ratio)
        {
            ratio = Math.Max(0.15, Math.Min(0.85, ratio));

            _isApplyingPaneRatio = true;
            try
            {
                WorkbookPaneRow.Height = new GridLength(ratio, GridUnitType.Star);
                SheetPaneRow.Height = new GridLength(1 - ratio, GridUnitType.Star);
            }
            finally
            {
                _isApplyingPaneRatio = false;
            }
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

        private void ApplySelectedTabIndex(int selectedTabIndex)
        {
            if (RootTabControl == null || RootTabControl.Items.Count == 0)
            {
                return;
            }

            selectedTabIndex = Math.Max(0, Math.Min(RootTabControl.Items.Count - 1, selectedTabIndex));

            _isApplyingSelectedTab = true;
            try
            {
                RootTabControl.SelectedIndex = selectedTabIndex;
            }
            finally
            {
                _isApplyingSelectedTab = false;
            }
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

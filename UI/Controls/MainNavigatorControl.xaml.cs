using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Threading;
using XlSpeedUp.Services;

namespace XlSpeedUp.UI.Controls
{
    public partial class MainNavigatorControl : UserControl
    {
        private int? _windowHandle;
        private bool _isPaneRatioApplied;
        private bool _isApplyingPaneRatio;
        private bool _isUserResizingSplitter;
        private bool _isSelectedTabApplied;
        private bool _isApplyingSelectedTab;

        public MainNavigatorControl()
        {
            InitializeComponent();
        }

        internal void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
        }

        private void MainNavigatorControl_Loaded(object sender, RoutedEventArgs e)
        {
            if (AddInContext.PaneStateService == null)
            {
                return;
            }

            AddInContext.PaneStateService.StateChanged -= PaneStateService_StateChanged;
            AddInContext.PaneStateService.StateChanged += PaneStateService_StateChanged;

            if (!_isPaneRatioApplied)
            {
                ApplyPaneRatio(AddInContext.PaneStateService?.CurrentState.WorkbookPaneRatio ?? 0.4);
                _isPaneRatioApplied = true;
            }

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
            _isUserResizingSplitter = true;
        }

        private void PaneSplitter_DragCompleted(object sender, DragCompletedEventArgs e)
        {
            if (_isApplyingPaneRatio)
            {
                _isUserResizingSplitter = false;
                return;
            }

            Dispatcher.BeginInvoke(
                new Action(SaveWorkbookPaneRatio),
                DispatcherPriority.Background);
        }

        private void SaveWorkbookPaneRatio()
        {
            try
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
            finally
            {
                _isUserResizingSplitter = false;
            }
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

            if (e.ChangeKind == PaneStateChangeKind.WorkbookPaneRatio && !_isUserResizingSplitter)
            {
                ApplyPaneRatio(AddInContext.PaneStateService.CurrentState.WorkbookPaneRatio);
            }
            else if (e.ChangeKind == PaneStateChangeKind.SelectedTabIndex)
            {
                ApplySelectedTabIndex(AddInContext.PaneStateService.CurrentState.SelectedTabIndex);
            }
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
    }
}

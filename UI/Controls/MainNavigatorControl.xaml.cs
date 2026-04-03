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

            if (_isPaneRatioApplied)
            {
                return;
            }

            ApplyPaneRatio(AddInContext.PaneStateService?.CurrentState.WorkbookPaneRatio ?? 0.4);
            _isPaneRatioApplied = true;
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
                _isUserResizingSplitter ||
                e.ChangeKind != PaneStateChangeKind.WorkbookPaneRatio ||
                (e.SourceWindowHandle.HasValue &&
                 _windowHandle.HasValue &&
                 e.SourceWindowHandle.Value == _windowHandle.Value))
            {
                return;
            }

            ApplyPaneRatio(AddInContext.PaneStateService.CurrentState.WorkbookPaneRatio);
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
    }
}

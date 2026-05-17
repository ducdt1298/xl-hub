using System.Windows.Forms;
using System.Windows.Forms.Integration;
using XlHub.Services;
using XlHub.UI.Controls;
using XlHub.ViewModels;

namespace XlHub.UI
{
    public sealed class TaskPaneHost : UserControl
    {
        private const int PaneWidthCommitDelayMilliseconds = 250;

        private readonly ElementHost _elementHost;
        private readonly MainNavigatorControl _navigatorControl;
        private readonly NavigatorViewModel _viewModel;
        private readonly Timer _paneWidthCommitTimer;
        private int? _windowHandle;
        private bool _isApplyingSharedWidth;
        private int? _pendingSharedWidthEcho;
        private int? _pendingPaneWidth;
        private int? _observedPaneWidth;
        private bool _hasPendingSharedWidthSync;

        public TaskPaneHost()
        {
            _navigatorControl = new MainNavigatorControl();
            _viewModel = new NavigatorViewModel(
                AddInContext.ExcelService,
                AddInContext.PaneStateService,
                AddInContext.NotesStoreService,
                AddInContext.WorkspaceStoreService);
            _navigatorControl.DataContext = _viewModel;

            _elementHost = new ElementHost
            {
                Dock = DockStyle.Fill,
                Child = _navigatorControl
            };

            _paneWidthCommitTimer = new Timer
            {
                Interval = PaneWidthCommitDelayMilliseconds
            };
            _paneWidthCommitTimer.Tick += PaneWidthCommitTimer_Tick;

            Controls.Add(_elementHost);
            SizeChanged += TaskPaneHost_SizeChanged;
        }

        internal void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
            _viewModel.AttachWindowHandle(windowHandle);
            _navigatorControl.AttachWindowHandle(windowHandle);
        }

        internal void MarkSharedWidthDirty()
        {
            _hasPendingSharedWidthSync = true;
        }

        internal void ClearPendingSharedWidthSync()
        {
            _hasPendingSharedWidthSync = false;
        }

        internal void BeginSharedWidthApply(int paneWidth)
        {
            _isApplyingSharedWidth = true;
            _pendingSharedWidthEcho = paneWidth;
        }

        internal void EndSharedWidthApply(bool applied)
        {
            _isApplyingSharedWidth = false;
            if (applied)
            {
                _hasPendingSharedWidthSync = false;
            }
        }

        internal void ApplySharedLayoutIfNeeded()
        {
            if (_windowHandle.HasValue && _hasPendingSharedWidthSync)
            {
                if (!CTPManager.TryApplySharedWidthForWindow(_windowHandle.Value))
                {
                    CancelPendingPaneWidthCommit();
                    _hasPendingSharedWidthSync = false;
                    ExcelInteropTrace.TraceDebug($"Skipping shared width apply for retired task pane on hwnd {_windowHandle.Value}.");
                }
            }

            _navigatorControl.ApplySharedPaneRatioIfNeeded();
        }

        internal void NotifyResizeInteractionCompleted()
        {
            Capture = false;
            _elementHost.Capture = false;
            _navigatorControl.RestoreTabInteractionAfterResize();
        }

        internal void ActivateSearchTabAndFocus()
        {
            _navigatorControl.ActivateSearchTabAndFocusInput();
        }

        internal void ActivateNavigatorTab()
        {
            _navigatorControl.ActivateNavigatorTab();
        }

        internal void RefreshNavigatorLayout()
        {
            _navigatorControl.RefreshNavigatorLayout();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                SizeChanged -= TaskPaneHost_SizeChanged;
                _paneWidthCommitTimer.Stop();
                _paneWidthCommitTimer.Tick -= PaneWidthCommitTimer_Tick;
                _paneWidthCommitTimer.Dispose();
                _viewModel?.Dispose();
                _elementHost?.Dispose();
            }

            base.Dispose(disposing);
        }

        private void TaskPaneHost_SizeChanged(object sender, System.EventArgs e)
        {
            if (!ShouldTrackHorizontalPaneWidth() ||
                !TryGetObservedLocalPaneWidth(out var paneWidth))
            {
                return;
            }

            if (_isApplyingSharedWidth)
            {
                return;
            }

            SchedulePaneWidthCommit(paneWidth);
        }

        private void PaneWidthCommitTimer_Tick(object sender, System.EventArgs e)
        {
            CommitPaneWidthIfNeeded();
        }

        private void SchedulePaneWidthCommit(int paneWidth)
        {
            if (paneWidth <= 0)
            {
                return;
            }

            if (_observedPaneWidth.HasValue &&
                _observedPaneWidth.Value == paneWidth &&
                _pendingPaneWidth.HasValue)
            {
                return;
            }

            var isNewCommitBurst = !_pendingPaneWidth.HasValue;
            _observedPaneWidth = paneWidth;
            _pendingPaneWidth = paneWidth;
            _paneWidthCommitTimer.Stop();
            _paneWidthCommitTimer.Start();

            if (isNewCommitBurst && _windowHandle.HasValue)
            {
                ExcelInteropTrace.TraceDebug(
                    $"Scheduled pane width commit for hwnd {_windowHandle.Value} using observed local width {paneWidth}.");
            }
        }

        private void CommitPaneWidthIfNeeded()
        {
            _paneWidthCommitTimer.Stop();

            if (!_pendingPaneWidth.HasValue ||
                !_windowHandle.HasValue)
            {
                return;
            }

            if (_isApplyingSharedWidth)
            {
                _paneWidthCommitTimer.Start();
                return;
            }

            if (!ShouldTrackHorizontalPaneWidth())
            {
                ExcelInteropTrace.TraceDebug(
                    $"Skipping pane width commit for inactive or non-horizontal task pane on hwnd {_windowHandle.Value}.");
                CancelPendingPaneWidthCommit();
                return;
            }

            if (!CTPManager.TryGetPaneWidthForWindow(_windowHandle.Value, out var paneWidth))
            {
                ExcelInteropTrace.TraceDebug(
                    $"Skipping pane width commit for retired task pane on hwnd {_windowHandle.Value}.");
                CancelPendingPaneWidthCommit();
                return;
            }

            if (_pendingSharedWidthEcho.HasValue &&
                _pendingSharedWidthEcho.Value == paneWidth)
            {
                ExcelInteropTrace.TraceDebug(
                    $"Skipping pane width commit echo for hwnd {_windowHandle.Value} at width {paneWidth}.");
                _pendingSharedWidthEcho = null;
                CancelPendingPaneWidthCommit();
                NotifyResizeInteractionCompleted();
                return;
            }

            _pendingSharedWidthEcho = null;
            _pendingPaneWidth = null;
            AddInContext.PaneStateService?.UpdatePaneWidth(paneWidth, _windowHandle);
            ExcelInteropTrace.TraceDebug(
                $"Committed shared pane width {paneWidth} for hwnd {_windowHandle.Value}.");
            NotifyResizeInteractionCompleted();
        }

        private void CancelPendingPaneWidthCommit()
        {
            _paneWidthCommitTimer.Stop();
            _pendingPaneWidth = null;
        }

        private bool ShouldTrackHorizontalPaneWidth()
        {
            var activeWindowHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
            var dockPosition = AddInContext.PaneStateService?.CurrentState.DockPosition;

            return _windowHandle.HasValue &&
                   activeWindowHandle.HasValue &&
                   _windowHandle.Value == activeWindowHandle.Value &&
                   (dockPosition == ExcelDna.Integration.CustomUI.MsoCTPDockPosition.msoCTPDockPositionLeft ||
                    dockPosition == ExcelDna.Integration.CustomUI.MsoCTPDockPosition.msoCTPDockPositionRight);
        }

        private bool TryGetObservedLocalPaneWidth(out int paneWidth)
        {
            paneWidth = ClientSize.Width;

            if (paneWidth <= 0)
            {
                _observedPaneWidth = null;
                return false;
            }

            return true;
        }
    }
}

using System.Windows.Forms;
using System.Windows.Forms.Integration;
using XlPilot.Services;
using XlPilot.UI.Controls;
using XlPilot.ViewModels;

namespace XlPilot.UI
{
    public sealed class TaskPaneHost : UserControl
    {
        private const int PaneWidthCommitDelayMilliseconds = 120;

        private readonly ElementHost _elementHost;
        private readonly MainNavigatorControl _navigatorControl;
        private readonly NavigatorViewModel _viewModel;
        private readonly Timer _paneWidthCommitTimer;
        private int? _windowHandle;
        private bool _isApplyingSharedWidth;
        private int? _pendingSharedWidthEcho;
        private int? _pendingPaneWidth;
        private bool _hasPendingSharedWidthSync;

        public TaskPaneHost()
        {
            _navigatorControl = new MainNavigatorControl();
            _viewModel = new NavigatorViewModel(
                AddInContext.ExcelService,
                AddInContext.PaneStateService);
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
            if (TryGetCurrentPaneWidthForSync(out var paneWidth))
            {
                if (_isApplyingSharedWidth)
                {
                    return;
                }

                if (_pendingSharedWidthEcho.HasValue &&
                    _pendingSharedWidthEcho.Value == paneWidth)
                {
                    _pendingSharedWidthEcho = null;
                    return;
                }

                _pendingSharedWidthEcho = null;
                SchedulePaneWidthCommit(paneWidth);
            }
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

            _pendingPaneWidth = paneWidth;
            _paneWidthCommitTimer.Stop();
            _paneWidthCommitTimer.Start();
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

            if (!TryGetCurrentPaneWidthForSync(out var paneWidth))
            {
                ExcelInteropTrace.TraceDebug($"Skipping pane width commit for retired or inactive task pane on hwnd {_windowHandle.Value}.");
                CancelPendingPaneWidthCommit();
                return;
            }

            _pendingPaneWidth = null;
            AddInContext.PaneStateService?.UpdatePaneWidth(paneWidth, _windowHandle);
            NotifyResizeInteractionCompleted();
        }

        private void CancelPendingPaneWidthCommit()
        {
            _paneWidthCommitTimer.Stop();
            _pendingPaneWidth = null;
        }

        private bool TryGetCurrentPaneWidthForSync(out int paneWidth)
        {
            paneWidth = 0;

            var activeWindowHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
            var dockPosition = AddInContext.PaneStateService?.CurrentState.DockPosition;
            return _windowHandle.HasValue &&
                   activeWindowHandle.HasValue &&
                   _windowHandle.Value == activeWindowHandle.Value &&
                   CTPManager.TryGetPaneWidthForWindow(_windowHandle.Value, out paneWidth) &&
                   (dockPosition == ExcelDna.Integration.CustomUI.MsoCTPDockPosition.msoCTPDockPositionLeft ||
                    dockPosition == ExcelDna.Integration.CustomUI.MsoCTPDockPosition.msoCTPDockPositionRight);
        }
    }
}

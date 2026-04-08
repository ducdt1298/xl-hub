using System.Windows.Forms;
using System.Windows.Forms.Integration;
using XlPilot.UI.Controls;
using XlPilot.ViewModels;

namespace XlPilot.UI
{
    public sealed class TaskPaneHost : UserControl
    {
        private readonly ElementHost _elementHost;
        private readonly MainNavigatorControl _navigatorControl;
        private readonly NavigatorViewModel _viewModel;
        private int? _windowHandle;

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

            Controls.Add(_elementHost);
            SizeChanged += TaskPaneHost_SizeChanged;
        }

        internal void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
            _viewModel.AttachWindowHandle(windowHandle);
            _navigatorControl.AttachWindowHandle(windowHandle);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                SizeChanged -= TaskPaneHost_SizeChanged;
                _viewModel?.Dispose();
                _elementHost?.Dispose();
            }

            base.Dispose(disposing);
        }

        private void TaskPaneHost_SizeChanged(object sender, System.EventArgs e)
        {
            var activeWindowHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
            var dockPosition = AddInContext.PaneStateService?.CurrentState.DockPosition;
            if (_windowHandle.HasValue &&
                activeWindowHandle.HasValue &&
                _windowHandle.Value == activeWindowHandle.Value &&
                CTPManager.TryGetPaneWidth(_windowHandle.Value, out var paneWidth) &&
                (dockPosition == ExcelDna.Integration.CustomUI.MsoCTPDockPosition.msoCTPDockPositionLeft ||
                 dockPosition == ExcelDna.Integration.CustomUI.MsoCTPDockPosition.msoCTPDockPositionRight))
            {
                AddInContext.PaneStateService?.UpdatePaneWidth(paneWidth, _windowHandle);
            }
        }
    }
}

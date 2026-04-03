using System.Windows.Forms;
using System.Windows.Forms.Integration;
using XlSpeedUp.UI.Controls;
using XlSpeedUp.ViewModels;

namespace XlSpeedUp.UI
{
    public sealed class TaskPaneHost : UserControl
    {
        private readonly ElementHost _elementHost;
        private readonly MainNavigatorControl _navigatorControl;
        private readonly NavigatorViewModel _viewModel;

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
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _viewModel?.Dispose();
                _elementHost?.Dispose();
            }

            base.Dispose(disposing);
        }
    }
}

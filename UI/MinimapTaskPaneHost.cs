using System;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using XlHub.Services;
using XlHub.UI.Controls;
using XlHub.ViewModels;

namespace XlHub.UI
{
    /// <summary>
    /// WinForms host for the standalone minimap Custom Task Pane (docked on the right edge,
    /// separate from the main XL Hub pane). Hosts the WPF <see cref="MinimapPanel"/> and owns
    /// its <see cref="MinimapViewModel"/>.
    /// </summary>
    public sealed class MinimapTaskPaneHost : UserControl
    {
        private const int WidthCommitDelayMilliseconds = 250;

        private readonly ElementHost _elementHost;
        private readonly MinimapPanel _minimapPanel;
        private readonly MinimapViewModel _viewModel;
        private readonly Timer _widthCommitTimer;
        private int? _windowHandle;
        private bool _isApplyingWidth;
        private int? _pendingWidth;

        public MinimapTaskPaneHost()
        {
            _minimapPanel = new MinimapPanel();
            _viewModel = new MinimapViewModel(AddInContext.ExcelService, AddInContext.PaneStateService);
            _minimapPanel.DataContext = _viewModel;

            _elementHost = new ElementHost
            {
                Dock = DockStyle.Fill,
                Child = _minimapPanel
            };

            _widthCommitTimer = new Timer
            {
                Interval = WidthCommitDelayMilliseconds
            };
            _widthCommitTimer.Tick += WidthCommitTimer_Tick;

            Controls.Add(_elementHost);
            SizeChanged += MinimapTaskPaneHost_SizeChanged;
        }

        internal void AttachWindowHandle(int windowHandle)
        {
            _windowHandle = windowHandle;
            _viewModel.AttachWindowHandle(windowHandle);
        }

        /// <summary>Suppresses width persistence while the manager programmatically sets the pane width.</summary>
        internal void BeginApplyingWidth() => _isApplyingWidth = true;

        internal void EndApplyingWidth() => _isApplyingWidth = false;

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                SizeChanged -= MinimapTaskPaneHost_SizeChanged;
                _widthCommitTimer.Stop();
                _widthCommitTimer.Tick -= WidthCommitTimer_Tick;
                _widthCommitTimer.Dispose();
                _viewModel?.Dispose();
                _elementHost?.Dispose();
            }

            base.Dispose(disposing);
        }

        private void MinimapTaskPaneHost_SizeChanged(object sender, EventArgs e)
        {
            if (_isApplyingWidth || !_windowHandle.HasValue)
            {
                return;
            }

            // Persist the resized width only when this window is the active one.
            var activeHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
            if (!activeHandle.HasValue || activeHandle.Value != _windowHandle.Value)
            {
                return;
            }

            var width = ClientSize.Width;
            if (width <= 0)
            {
                return;
            }

            _pendingWidth = width;
            _widthCommitTimer.Stop();
            _widthCommitTimer.Start();
        }

        private void WidthCommitTimer_Tick(object sender, EventArgs e)
        {
            _widthCommitTimer.Stop();

            if (!_pendingWidth.HasValue || !_windowHandle.HasValue)
            {
                return;
            }

            var width = _pendingWidth.Value;
            _pendingWidth = null;
            AddInContext.PaneStateService?.UpdateMinimapWidth(width, _windowHandle);
        }
    }
}

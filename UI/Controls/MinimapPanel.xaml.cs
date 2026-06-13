using System.Windows.Controls;
using System.Windows.Data;
using XlHub.ViewModels;

namespace XlHub.UI.Controls
{
    public partial class MinimapPanel : UserControl
    {
        private readonly MinimapCanvas _canvas;

        public MinimapPanel()
        {
            InitializeComponent();

            _canvas = new MinimapCanvas();
            _canvas.SetBinding(MinimapCanvas.ModelProperty, new Binding("CurrentMap"));
            _canvas.SetBinding(MinimapCanvas.ViewportProperty, new Binding("CurrentMap.Viewport"));
            _canvas.JumpRequested += OnCanvasJumpRequested;
            _canvas.ScrubRequested += OnCanvasScrubRequested;

            CanvasHost.Child = _canvas;

            IsVisibleChanged += MinimapPanel_IsVisibleChanged;
        }

        private void OnCanvasScrubRequested(object sender, MinimapRowEventArgs e)
        {
            if (DataContext is MinimapViewModel viewModel)
            {
                viewModel.ScrubTo(e.Row);
            }
        }

        private void MinimapPanel_IsVisibleChanged(object sender, System.Windows.DependencyPropertyChangedEventArgs e)
        {
            if (DataContext is MinimapViewModel viewModel)
            {
                viewModel.SetPaneShown(IsVisible);
            }
        }

        private void OnCanvasJumpRequested(object sender, MinimapRowEventArgs e)
        {
            if (DataContext is MinimapViewModel viewModel)
            {
                viewModel.JumpToRow(e.Row);
            }
        }
    }
}

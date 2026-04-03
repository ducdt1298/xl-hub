using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;

namespace XlSpeedUp.UI.Controls
{
    public partial class MainNavigatorControl : UserControl
    {
        private bool _isPaneRatioApplied;

        public MainNavigatorControl()
        {
            InitializeComponent();
        }

        private void MainNavigatorControl_Loaded(object sender, RoutedEventArgs e)
        {
            if (_isPaneRatioApplied)
            {
                return;
            }

            var ratio = AddInContext.PaneStateService?.CurrentState.WorkbookPaneRatio ?? 0.4;
            ratio = Math.Max(0.15, Math.Min(0.85, ratio));

            WorkbookPaneRow.Height = new GridLength(ratio, GridUnitType.Star);
            SheetPaneRow.Height = new GridLength(1 - ratio, GridUnitType.Star);
            _isPaneRatioApplied = true;
        }

        private void PaneSplitter_DragCompleted(object sender, DragCompletedEventArgs e)
        {
            var totalHeight = WorkbookPaneRow.ActualHeight + SheetPaneRow.ActualHeight;
            if (totalHeight <= 0)
            {
                return;
            }

            var ratio = WorkbookPaneRow.ActualHeight / totalHeight;
            AddInContext.PaneStateService?.UpdateWorkbookPaneRatio(ratio);
        }
    }
}

using System.Windows;
using XlPilot.Services;

namespace XlPilot.UI
{
    public partial class NavigatorSettingsWindow : Window
    {
        internal NavigatorSettingsWindow(WorkbookMonitorMode currentMode)
        {
            InitializeComponent();
            SelectedMonitorMode = currentMode;

            switch (currentMode)
            {
                case WorkbookMonitorMode.GroupByMonitor:
                    GroupByMonitorRadio.IsChecked = true;
                    break;
                case WorkbookMonitorMode.CurrentMonitorOnly:
                    ThisMonitorOnlyRadio.IsChecked = true;
                    break;
                default:
                    AllWorkbooksRadio.IsChecked = true;
                    break;
            }
        }

        internal WorkbookMonitorMode SelectedMonitorMode { get; private set; }

        private void OkButton_Click(object sender, RoutedEventArgs e)
        {
            if (GroupByMonitorRadio.IsChecked == true)
            {
                SelectedMonitorMode = WorkbookMonitorMode.GroupByMonitor;
            }
            else if (ThisMonitorOnlyRadio.IsChecked == true)
            {
                SelectedMonitorMode = WorkbookMonitorMode.CurrentMonitorOnly;
            }
            else
            {
                SelectedMonitorMode = WorkbookMonitorMode.All;
            }

            DialogResult = true;
        }
    }
}

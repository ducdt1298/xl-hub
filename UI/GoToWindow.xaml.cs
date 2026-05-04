using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;

namespace XlHub.UI
{
    public partial class GoToWindow : Window
    {
        public GoToWindow(string initialText)
        {
            InitializeComponent();
            InputTextBox.Text = initialText ?? string.Empty;
            Loaded += GoToWindow_Loaded;
        }

        private void GoToWindow_Loaded(object sender, RoutedEventArgs e)
        {
            PositionWindow();
            InputTextBox.Focus();
            InputTextBox.SelectAll();
        }

        private void GoButton_Click(object sender, RoutedEventArgs e)
        {
            Submit();
        }

        private void CancelButton_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }

        private void InputTextBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                Submit();
                e.Handled = true;
            }
            else if (e.Key == Key.Escape)
            {
                Close();
                e.Handled = true;
            }
        }

        private void InputTextBox_TextChanged(object sender, System.Windows.Controls.TextChangedEventArgs e)
        {
            ClearError();
        }

        private void Submit()
        {
            var excelService = AddInContext.ExcelService;
            if (excelService == null)
            {
                ShowError("XL Hub hiện không sẵn sàng.");
                return;
            }

            if (!excelService.TryGoToInput(InputTextBox.Text, out var error))
            {
                ShowError(error);
                return;
            }

            DialogResult = true;
        }

        private void ClearError()
        {
            ErrorTextBlock.Text = string.Empty;
            ErrorTextBlock.Visibility = Visibility.Collapsed;
        }

        private void ShowError(string error)
        {
            ErrorTextBlock.Text = string.IsNullOrWhiteSpace(error)
                ? "Không thể thực hiện Go To."
                : error;
            ErrorTextBlock.Visibility = Visibility.Visible;

            Dispatcher.BeginInvoke(new Action(() =>
            {
                InputTextBox.Focus();
                InputTextBox.SelectAll();
            }));
        }

        private void PositionWindow()
        {
            UpdateLayout();

            var ownerHandle = new WindowInteropHelper(this).Owner;
            var targetScreen = ownerHandle != IntPtr.Zero
                ? System.Windows.Forms.Screen.FromHandle(ownerHandle)
                : System.Windows.Forms.Screen.PrimaryScreen;
            var workingArea = targetScreen?.WorkingArea ?? System.Windows.Forms.Screen.PrimaryScreen.WorkingArea;

            var transformFromDevice =
                PresentationSource.FromVisual(this)?.CompositionTarget?.TransformFromDevice ??
                Matrix.Identity;
            var workingAreaTopLeft = transformFromDevice.Transform(new Point(workingArea.Left, workingArea.Top));
            var workingAreaBottomRight = transformFromDevice.Transform(new Point(workingArea.Right, workingArea.Bottom));

            var workingAreaWidth = Math.Max(0d, workingAreaBottomRight.X - workingAreaTopLeft.X);
            var workingAreaHeight = Math.Max(0d, workingAreaBottomRight.Y - workingAreaTopLeft.Y);
            var windowWidth = ActualWidth > 0 ? ActualWidth : Width;
            var windowHeight = ActualHeight > 0 ? ActualHeight : Height;

            var centeredLeft = workingAreaTopLeft.X + ((workingAreaWidth - windowWidth) / 2d);
            var shiftedLeft = centeredLeft - (workingAreaWidth * 0.10d);
            var centeredTop = workingAreaTopLeft.Y + ((workingAreaHeight - windowHeight) / 2d);

            Left = Math.Max(workingAreaTopLeft.X, Math.Min(shiftedLeft, workingAreaBottomRight.X - windowWidth));
            Top = Math.Max(workingAreaTopLeft.Y, Math.Min(centeredTop, workingAreaBottomRight.Y - windowHeight));
        }
    }
}

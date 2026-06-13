using System;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using XlHub.ViewModels;

namespace XlHub.UI
{
    public partial class NavigatorSettingsWindow : Window
    {
        private readonly NavigatorSettingsViewModel _viewModel;

        internal NavigatorSettingsWindow(NavigatorSettingsSnapshot snapshot)
        {
            InitializeComponent();
            _viewModel = new NavigatorSettingsViewModel(snapshot);
            DataContext = _viewModel;
        }

        internal NavigatorSettingsSnapshot Result { get; private set; }

        private void OkButton_Click(object sender, RoutedEventArgs e)
        {
            if (_viewModel.HasDuplicateShortcuts())
            {
                _viewModel.SelectKeyboardSection();
                MessageBox.Show(
                    this,
                    "Choose different shortcuts for Next workbook, Previous workbook, Linked workbook, Go To, Search, Fit Shape Text, Hub Panel, Navigator, and Visual Bookmark.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            Result = _viewModel.CreateSnapshot();
            DialogResult = true;
        }

        private void ShortcutKeyBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
            if (sender is not TextBox textBox ||
                !TryGetShortcutTarget(textBox.Tag, out var target))
            {
                return;
            }

            var captured = TryCaptureKey(e);
            if (captured == null)
            {
                return;
            }

            _viewModel.SetShortcut(target, captured);
            _viewModel.EndShortcutCapture(target);
        }

        private void ShortcutKeyBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox &&
                TryGetShortcutTarget(textBox.Tag, out var target))
            {
                _viewModel.BeginShortcutCapture(target);
            }
        }

        private void ShortcutKeyBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox &&
                TryGetShortcutTarget(textBox.Tag, out var target))
            {
                _viewModel.EndShortcutCapture(target);
            }
        }

        private static bool TryGetShortcutTarget(object tag, out ShortcutTarget target)
        {
            switch (tag?.ToString())
            {
                case "Next":
                    target = ShortcutTarget.Next;
                    return true;
                case "Previous":
                    target = ShortcutTarget.Previous;
                    return true;
                case "Linked":
                    target = ShortcutTarget.Linked;
                    return true;
                case "GoTo":
                    target = ShortcutTarget.GoTo;
                    return true;
                case "Search":
                    target = ShortcutTarget.Search;
                    return true;
                case "FitShapeText":
                    target = ShortcutTarget.FitShapeText;
                    return true;
                case "HubPanel":
                    target = ShortcutTarget.HubPanel;
                    return true;
                case "NavigatorTab":
                    target = ShortcutTarget.NavigatorTab;
                    return true;
                case "VisualBookmark":
                    target = ShortcutTarget.VisualBookmark;
                    return true;
                default:
                    target = default;
                    return false;
            }
        }

        private static string TryCaptureKey(KeyEventArgs e)
        {
            var key = e.Key == Key.System ? e.SystemKey : e.Key;
            if (IsModifierOrIgnoredKey(key))
            {
                return null;
            }

            var modifiers = Keyboard.Modifiers;
            if (modifiers == ModifierKeys.None)
            {
                return null;
            }

            var keyChar = GetExcelKeyChar(key);
            if (keyChar == null)
            {
                return null;
            }

            var builder = new StringBuilder();
            if ((modifiers & ModifierKeys.Control) != 0)
            {
                builder.Append('^');
            }

            if ((modifiers & ModifierKeys.Alt) != 0)
            {
                builder.Append('%');
            }

            if ((modifiers & ModifierKeys.Shift) != 0)
            {
                builder.Append('+');
            }

            builder.Append(keyChar);
            return builder.ToString();
        }

        private static bool IsModifierOrIgnoredKey(Key key)
        {
            return key == Key.LeftCtrl ||
                   key == Key.RightCtrl ||
                   key == Key.LeftAlt ||
                   key == Key.RightAlt ||
                   key == Key.LeftShift ||
                   key == Key.RightShift ||
                   key == Key.LWin ||
                   key == Key.RWin ||
                   key == Key.Escape;
        }

        private static string GetExcelKeyChar(Key key)
        {
            if (key >= Key.D0 && key <= Key.D9)
            {
                return ((char)('0' + (key - Key.D0))).ToString();
            }

            if (key >= Key.NumPad0 && key <= Key.NumPad9)
            {
                return ((char)('0' + (key - Key.NumPad0))).ToString();
            }

            if (key >= Key.A && key <= Key.Z)
            {
                return ((char)('a' + (key - Key.A))).ToString();
            }

            if (key >= Key.F1 && key <= Key.F24)
            {
                return $"{{F{key - Key.F1 + 1}}}";
            }

            switch (key)
            {
                case Key.OemTilde:
                    return "`";
                case Key.OemMinus:
                    return "-";
                case Key.OemPlus:
                    return "=";
                case Key.OemOpenBrackets:
                    return "[";
                case Key.OemCloseBrackets:
                    return "]";
                case Key.OemPipe:
                    return "\\";
                case Key.OemSemicolon:
                    return ";";
                case Key.OemQuotes:
                    return "'";
                case Key.OemComma:
                    return ",";
                case Key.OemPeriod:
                    return ".";
                case Key.OemQuestion:
                    return "/";
                case Key.Space:
                    return " ";
                case Key.Tab:
                    return "{TAB}";
                case Key.Delete:
                    return "{DELETE}";
                case Key.Insert:
                    return "{INSERT}";
                case Key.Home:
                    return "{HOME}";
                case Key.End:
                    return "{END}";
                case Key.PageUp:
                    return "{PGUP}";
                case Key.PageDown:
                    return "{PGDN}";
                default:
                    return null;
            }
        }
    }
}

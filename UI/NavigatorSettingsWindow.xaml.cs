using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using XlHub.Services;

namespace XlHub.UI
{
    public partial class NavigatorSettingsWindow : Window
    {
        private const string PressingPrompt = "Press a key...";

        internal NavigatorSettingsWindow(
            WorkbookMonitorMode currentMode,
            string nextWorkbookKey,
            string prevWorkbookKey,
            string linkedWorkbookKey,
            string goToShortcutKey,
            WorkbookSyncClosePolicy syncClosePolicy,
            PanelPositionMode panelPositionMode,
            bool horizontalLayoutOnPortrait,
            bool showPerformanceMonitor,
            int performanceMonitorIntervalSeconds,
            bool showNotesTab,
            bool showWorkspacesTab)
        {
            InitializeComponent();
            SidebarListBox.SelectedIndex = 0;
            ApplySelectedSettingsSection();

            SelectedMonitorMode = currentMode;
            SelectedNextKey = string.IsNullOrWhiteSpace(nextWorkbookKey)
                ? PaneState.DefaultNextWorkbookKey
                : nextWorkbookKey;
            SelectedPrevKey = string.IsNullOrWhiteSpace(prevWorkbookKey)
                ? PaneState.DefaultPrevWorkbookKey
                : prevWorkbookKey;
            SelectedLinkedKey = string.IsNullOrWhiteSpace(linkedWorkbookKey)
                ? PaneState.DefaultLinkedWorkbookKey
                : linkedWorkbookKey;
            SelectedGoToKey = string.IsNullOrWhiteSpace(goToShortcutKey)
                ? PaneState.DefaultGoToShortcutKey
                : goToShortcutKey;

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

            BreakSyncRadio.IsChecked = syncClosePolicy == WorkbookSyncClosePolicy.BreakSync;
            CascadeCloseRadio.IsChecked = syncClosePolicy == WorkbookSyncClosePolicy.CascadeClose;

            SharedPositionRadio.IsChecked = panelPositionMode != PanelPositionMode.PerMonitor;
            PerMonitorPositionRadio.IsChecked = panelPositionMode == PanelPositionMode.PerMonitor;

            HorizontalLayoutOnPortraitCheckbox.IsChecked = horizontalLayoutOnPortrait;
            ShowPerformanceMonitorCheckbox.IsChecked = showPerformanceMonitor;
            SelectPerformanceMonitorInterval(performanceMonitorIntervalSeconds);
            ShowNotesTabCheckbox.IsChecked = showNotesTab;
            ShowWorkspacesTabCheckbox.IsChecked = showWorkspacesTab;

            NextKeyBox.Text = FormatKeyForDisplay(SelectedNextKey);
            PrevKeyBox.Text = FormatKeyForDisplay(SelectedPrevKey);
            LinkedKeyBox.Text = FormatKeyForDisplay(SelectedLinkedKey);
            GoToKeyBox.Text = FormatKeyForDisplay(SelectedGoToKey);
        }

        internal WorkbookMonitorMode SelectedMonitorMode { get; private set; }

        internal string SelectedNextKey { get; private set; }

        internal string SelectedPrevKey { get; private set; }

        internal string SelectedLinkedKey { get; private set; }

        internal string SelectedGoToKey { get; private set; }

        internal WorkbookSyncClosePolicy SelectedSyncClosePolicy =>
            CascadeCloseRadio.IsChecked == true
                ? WorkbookSyncClosePolicy.CascadeClose
                : WorkbookSyncClosePolicy.BreakSync;

        internal PanelPositionMode SelectedPanelPositionMode =>
            PerMonitorPositionRadio.IsChecked == true
                ? PanelPositionMode.PerMonitor
                : PanelPositionMode.Shared;

        internal bool SelectedHorizontalLayoutOnPortrait =>
            HorizontalLayoutOnPortraitCheckbox.IsChecked == true;

        internal bool SelectedShowPerformanceMonitor =>
            ShowPerformanceMonitorCheckbox.IsChecked == true;

        internal int SelectedPerformanceMonitorIntervalSeconds =>
            GetSelectedPerformanceMonitorIntervalSeconds();

        internal bool SelectedShowNotesTab =>
            ShowNotesTabCheckbox.IsChecked == true;

        internal bool SelectedShowWorkspacesTab =>
            ShowWorkspacesTabCheckbox.IsChecked == true;

        private void OkButton_Click(object sender, RoutedEventArgs e)
        {
            if (HasDuplicateShortcuts())
            {
                SidebarListBox.SelectedIndex = 1;
                ApplySelectedSettingsSection();
                MessageBox.Show(
                    this,
                    "Choose different shortcuts for Next workbook, Previous workbook, Linked workbook, and Go To.",
                    "XL Hub",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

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

        private void SidebarListBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            ApplySelectedSettingsSection();
        }

        private void ApplySelectedSettingsSection()
        {
            var isKeyboard = SidebarListBox.SelectedIndex == 1;
            if (NavigatorPanel == null || KeyboardPanel == null)
            {
                return;
            }

            NavigatorPanel.Visibility = isKeyboard ? Visibility.Collapsed : Visibility.Visible;
            KeyboardPanel.Visibility = isKeyboard ? Visibility.Visible : Visibility.Collapsed;
        }

        private void SelectPerformanceMonitorInterval(int seconds)
        {
            var normalizedSeconds = PaneState.ClampPerformanceMonitorIntervalSeconds(seconds);
            foreach (var item in PerformanceMonitorIntervalComboBox.Items)
            {
                if (item is ComboBoxItem comboBoxItem &&
                    int.TryParse(comboBoxItem.Tag?.ToString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var itemSeconds) &&
                    itemSeconds == normalizedSeconds)
                {
                    PerformanceMonitorIntervalComboBox.SelectedItem = comboBoxItem;
                    return;
                }
            }

            PerformanceMonitorIntervalComboBox.SelectedIndex = 2;
        }

        private int GetSelectedPerformanceMonitorIntervalSeconds()
        {
            if (PerformanceMonitorIntervalComboBox.SelectedItem is ComboBoxItem comboBoxItem &&
                int.TryParse(comboBoxItem.Tag?.ToString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var seconds))
            {
                return PaneState.ClampPerformanceMonitorIntervalSeconds(seconds);
            }

            return PaneState.DefaultPerformanceMonitorIntervalSeconds;
        }

        private void NextKeyBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
            var captured = TryCaptureKey(e);
            if (captured == null)
            {
                return;
            }

            SelectedNextKey = captured;
            NextKeyBox.Text = FormatKeyForDisplay(captured);
        }

        private void PrevKeyBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
            var captured = TryCaptureKey(e);
            if (captured == null)
            {
                return;
            }

            SelectedPrevKey = captured;
            PrevKeyBox.Text = FormatKeyForDisplay(captured);
        }

        private void LinkedKeyBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
            var captured = TryCaptureKey(e);
            if (captured == null)
            {
                return;
            }

            SelectedLinkedKey = captured;
            LinkedKeyBox.Text = FormatKeyForDisplay(captured);
        }

        private void GoToKeyBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
            var captured = TryCaptureKey(e);
            if (captured == null)
            {
                return;
            }

            SelectedGoToKey = captured;
            GoToKeyBox.Text = FormatKeyForDisplay(captured);
        }

        private void KeyBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox)
            {
                textBox.Text = PressingPrompt;
            }
        }

        private void KeyBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox)
            {
                var key = ReferenceEquals(textBox, NextKeyBox)
                    ? SelectedNextKey
                    : ReferenceEquals(textBox, PrevKeyBox)
                        ? SelectedPrevKey
                        : ReferenceEquals(textBox, LinkedKeyBox)
                            ? SelectedLinkedKey
                            : SelectedGoToKey;
                textBox.Text = FormatKeyForDisplay(key);
            }
        }

        private void ResetNextKey_Click(object sender, RoutedEventArgs e)
        {
            SelectedNextKey = PaneState.DefaultNextWorkbookKey;
            NextKeyBox.Text = FormatKeyForDisplay(SelectedNextKey);
        }

        private void ResetPrevKey_Click(object sender, RoutedEventArgs e)
        {
            SelectedPrevKey = PaneState.DefaultPrevWorkbookKey;
            PrevKeyBox.Text = FormatKeyForDisplay(SelectedPrevKey);
        }

        private void ResetLinkedKey_Click(object sender, RoutedEventArgs e)
        {
            SelectedLinkedKey = PaneState.DefaultLinkedWorkbookKey;
            LinkedKeyBox.Text = FormatKeyForDisplay(SelectedLinkedKey);
        }

        private void ResetGoToKey_Click(object sender, RoutedEventArgs e)
        {
            SelectedGoToKey = PaneState.DefaultGoToShortcutKey;
            GoToKeyBox.Text = FormatKeyForDisplay(SelectedGoToKey);
        }

        private bool HasDuplicateShortcuts()
        {
            var shortcuts = new[]
            {
                SelectedNextKey,
                SelectedPrevKey,
                SelectedLinkedKey,
                SelectedGoToKey
            };

            for (var leftIndex = 0; leftIndex < shortcuts.Length; leftIndex++)
            {
                if (string.IsNullOrWhiteSpace(shortcuts[leftIndex]))
                {
                    continue;
                }

                for (var rightIndex = leftIndex + 1; rightIndex < shortcuts.Length; rightIndex++)
                {
                    if (string.Equals(shortcuts[leftIndex], shortcuts[rightIndex], StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }

            return false;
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

            if (key >= Key.F1 && key <= Key.F15)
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

        private static string FormatKeyForDisplay(string onKey)
        {
            if (string.IsNullOrEmpty(onKey))
            {
                return string.Empty;
            }

            var parts = new List<string>();
            var index = 0;
            while (index < onKey.Length &&
                   (onKey[index] == '%' || onKey[index] == '^' || onKey[index] == '+'))
            {
                switch (onKey[index])
                {
                    case '%':
                        parts.Add("Alt");
                        break;
                    case '^':
                        parts.Add("Ctrl");
                        break;
                    case '+':
                        parts.Add("Shift");
                        break;
                }

                index++;
            }

            if (index >= onKey.Length)
            {
                return string.Join(" + ", parts);
            }

            var remainder = onKey.Substring(index);
            if (remainder.StartsWith("{", StringComparison.Ordinal) &&
                remainder.EndsWith("}", StringComparison.Ordinal))
            {
                parts.Add(remainder.Substring(1, remainder.Length - 2));
            }
            else
            {
                parts.Add(remainder.ToUpperInvariant());
            }

            return string.Join(" + ", parts);
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using XlPilot.Models;

namespace XlPilot.UI.Controls
{
    public sealed class SearchHighlightTextBlock : UserControl
    {
        public static readonly DependencyProperty ValueTextProperty =
            DependencyProperty.Register(
                nameof(ValueText),
                typeof(string),
                typeof(SearchHighlightTextBlock),
                new PropertyMetadata(string.Empty, OnValueTextChanged));

        public static readonly DependencyProperty MatchSpansProperty =
            DependencyProperty.Register(
                nameof(MatchSpans),
                typeof(IEnumerable<SearchTextSpan>),
                typeof(SearchHighlightTextBlock),
                new PropertyMetadata(null, OnMatchSpansChanged));

        public static readonly DependencyProperty IsValueTextSelectableProperty =
            DependencyProperty.Register(
                nameof(IsValueTextSelectable),
                typeof(bool),
                typeof(SearchHighlightTextBlock),
                new FrameworkPropertyMetadata(
                    false,
                    FrameworkPropertyMetadataOptions.BindsTwoWayByDefault,
                    OnIsValueTextSelectableChanged));

        private readonly Grid _rootGrid;
        private readonly TextBlock _displayTextBlock;
        private readonly TextBox _selectionTextBox;
        private int _focusActivationVersion;

        public SearchHighlightTextBlock()
        {
            Focusable = false;
            Cursor = Cursors.Arrow;

            _displayTextBlock = new TextBlock
            {
                VerticalAlignment = VerticalAlignment.Center,
                TextWrapping = TextWrapping.NoWrap,
                TextTrimming = TextTrimming.None
            };

            _selectionTextBox = new TextBox
            {
                IsReadOnly = true,
                BorderThickness = new Thickness(0),
                Background = Brushes.Transparent,
                Padding = new Thickness(0),
                Visibility = Visibility.Collapsed,
                TextWrapping = TextWrapping.NoWrap,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
                VerticalScrollBarVisibility = ScrollBarVisibility.Hidden
            };

            BindTextElementProperty(_displayTextBlock, TextElement.FontFamilyProperty, nameof(FontFamily));
            BindTextElementProperty(_displayTextBlock, TextElement.FontSizeProperty, nameof(FontSize));
            BindTextElementProperty(_displayTextBlock, TextElement.FontWeightProperty, nameof(FontWeight));
            BindTextElementProperty(_displayTextBlock, TextElement.FontStyleProperty, nameof(FontStyle));
            BindTextElementProperty(_displayTextBlock, TextElement.ForegroundProperty, nameof(Foreground));

            BindControlProperty(_selectionTextBox, Control.FontFamilyProperty, nameof(FontFamily));
            BindControlProperty(_selectionTextBox, Control.FontSizeProperty, nameof(FontSize));
            BindControlProperty(_selectionTextBox, Control.FontWeightProperty, nameof(FontWeight));
            BindControlProperty(_selectionTextBox, Control.FontStyleProperty, nameof(FontStyle));
            BindControlProperty(_selectionTextBox, Control.ForegroundProperty, nameof(Foreground));

            _rootGrid = new Grid();
            _rootGrid.Children.Add(_displayTextBlock);
            _rootGrid.Children.Add(_selectionTextBox);
            Content = _rootGrid;

            PreviewMouseLeftButtonDown += SearchHighlightTextBlock_PreviewMouseLeftButtonDown;
            _selectionTextBox.LostKeyboardFocus += SelectionTextBox_LostKeyboardFocus;
            _selectionTextBox.PreviewKeyDown += SelectionTextBox_PreviewKeyDown;

            RenderDisplayText();
            ApplyValueTextSelectableState();
        }

        public string ValueText
        {
            get => (string)GetValue(ValueTextProperty);
            set => SetValue(ValueTextProperty, value);
        }

        public IEnumerable<SearchTextSpan> MatchSpans
        {
            get => (IEnumerable<SearchTextSpan>)GetValue(MatchSpansProperty);
            set => SetValue(MatchSpansProperty, value);
        }

        public bool IsValueTextSelectable
        {
            get => (bool)GetValue(IsValueTextSelectableProperty);
            set => SetValue(IsValueTextSelectableProperty, value);
        }

        private static void OnValueTextChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is SearchHighlightTextBlock control)
            {
                control.RenderDisplayText();
            }
        }

        private static void OnMatchSpansChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is SearchHighlightTextBlock control)
            {
                control.RenderDisplayText();
            }
        }

        private static void OnIsValueTextSelectableChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is SearchHighlightTextBlock control)
            {
                control.ApplyValueTextSelectableState();
            }
        }

        private void RenderDisplayText()
        {
            var text = ValueText ?? string.Empty;
            _selectionTextBox.Text = text;
            _displayTextBlock.Inlines.Clear();

            var spans = NormalizeSpans(MatchSpans, text.Length);
            if (spans.Count == 0)
            {
                _displayTextBlock.Inlines.Add(new Run(text));
                return;
            }

            var cursor = 0;
            foreach (var span in spans)
            {
                if (span.StartIndex > cursor)
                {
                    _displayTextBlock.Inlines.Add(new Run(text.Substring(cursor, span.StartIndex - cursor)));
                }

                var highlightedText = text.Substring(span.StartIndex, span.Length);
                _displayTextBlock.Inlines.Add(new Run(highlightedText)
                {
                    FontWeight = FontWeights.Bold
                });

                cursor = span.StartIndex + span.Length;
            }

            if (cursor < text.Length)
            {
                _displayTextBlock.Inlines.Add(new Run(text.Substring(cursor)));
            }
        }

        private void ApplyValueTextSelectableState()
        {
            Cursor = IsValueTextSelectable ? Cursors.IBeam : Cursors.Arrow;
            _displayTextBlock.Visibility = IsValueTextSelectable ? Visibility.Collapsed : Visibility.Visible;
            _selectionTextBox.Visibility = IsValueTextSelectable ? Visibility.Visible : Visibility.Collapsed;

            if (!IsValueTextSelectable)
            {
                _focusActivationVersion++;
                _selectionTextBox.Select(0, 0);
                return;
            }

            var scheduledVersion = ++_focusActivationVersion;
            Dispatcher.BeginInvoke(
                new Action(() =>
                {
                    if (scheduledVersion != _focusActivationVersion ||
                        !IsValueTextSelectable ||
                        !IsLoaded ||
                        !IsVisible ||
                        (!IsMouseOver && !_selectionTextBox.IsMouseOver && !IsKeyboardFocusWithin))
                    {
                        return;
                    }

                    _selectionTextBox.Focus();
                    _selectionTextBox.SelectAll();
                    Keyboard.Focus(_selectionTextBox);
                }),
                DispatcherPriority.Background);
        }

        private void SearchHighlightTextBlock_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (!IsValueTextSelectable)
            {
                if (FindAncestor<ListViewItem>(this) is ListViewItem item)
                {
                    item.IsSelected = true;
                    item.Focus();
                }

                if (e.ClickCount >= 2)
                {
                    SetCurrentValue(IsValueTextSelectableProperty, true);
                }

                e.Handled = true;
            }
        }

        private void SelectionTextBox_LostKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
        {
            if (!IsKeyboardFocusWithin)
            {
                SetCurrentValue(IsValueTextSelectableProperty, false);
            }
        }

        private void SelectionTextBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Escape)
            {
                return;
            }

            SetCurrentValue(IsValueTextSelectableProperty, false);
            if (FindAncestor<ListViewItem>(this) is ListViewItem item)
            {
                item.Focus();
                Keyboard.Focus(item);
            }

            e.Handled = true;
        }

        private static List<SearchTextSpan> NormalizeSpans(IEnumerable<SearchTextSpan> spans, int textLength)
        {
            var normalized = new List<SearchTextSpan>();
            if (spans == null || textLength <= 0)
            {
                return normalized;
            }

            foreach (var span in spans
                .Where(item => item != null && item.Length > 0)
                .OrderBy(item => item.StartIndex))
            {
                var startIndex = Math.Max(0, span.StartIndex);
                if (startIndex >= textLength)
                {
                    continue;
                }

                var length = Math.Min(span.Length, textLength - startIndex);
                if (length <= 0)
                {
                    continue;
                }

                normalized.Add(new SearchTextSpan(startIndex, length));
            }

            return normalized;
        }

        private static void BindTextElementProperty(FrameworkElement target, DependencyProperty targetProperty, string sourceProperty)
        {
            target.SetBinding(
                targetProperty,
                new Binding(sourceProperty)
                {
                    RelativeSource = new RelativeSource(RelativeSourceMode.FindAncestor, typeof(SearchHighlightTextBlock), 1)
                });
        }

        private static void BindControlProperty(Control target, DependencyProperty targetProperty, string sourceProperty)
        {
            target.SetBinding(
                targetProperty,
                new Binding(sourceProperty)
                {
                    RelativeSource = new RelativeSource(RelativeSourceMode.FindAncestor, typeof(SearchHighlightTextBlock), 1)
                });
        }

        private static T FindAncestor<T>(DependencyObject current)
            where T : DependencyObject
        {
            while (current != null)
            {
                if (current is T match)
                {
                    return match;
                }

                current = GetParentObject(current);
            }

            return null;
        }

        private static DependencyObject GetParentObject(DependencyObject current)
        {
            if (current == null)
            {
                return null;
            }

            if (current is FrameworkContentElement contentElement)
            {
                return contentElement.Parent;
            }

            try
            {
                return VisualTreeHelper.GetParent(current) ?? LogicalTreeHelper.GetParent(current);
            }
            catch (InvalidOperationException)
            {
                return LogicalTreeHelper.GetParent(current);
            }
        }
    }
}

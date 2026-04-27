using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Media;
using XlHub.Models;

namespace XlHub.UI.Controls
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

        private readonly TextBlock _displayTextBlock;

        public SearchHighlightTextBlock()
        {
            Focusable = false;

            _displayTextBlock = new TextBlock
            {
                VerticalAlignment = VerticalAlignment.Center,
                TextWrapping = TextWrapping.NoWrap,
                TextTrimming = TextTrimming.None
            };

            BindTextElementProperty(_displayTextBlock, TextElement.FontFamilyProperty, nameof(FontFamily));
            BindTextElementProperty(_displayTextBlock, TextElement.FontSizeProperty, nameof(FontSize));
            BindTextElementProperty(_displayTextBlock, TextElement.FontWeightProperty, nameof(FontWeight));
            BindTextElementProperty(_displayTextBlock, TextElement.FontStyleProperty, nameof(FontStyle));
            BindTextElementProperty(_displayTextBlock, TextElement.ForegroundProperty, nameof(Foreground));

            Content = _displayTextBlock;

            RenderDisplayText();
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

        private void RenderDisplayText()
        {
            var text = ValueText ?? string.Empty;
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

    }
}

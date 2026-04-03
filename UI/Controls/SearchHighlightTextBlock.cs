using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using XlSpeedUp.Models;

namespace XlSpeedUp.UI.Controls
{
    public sealed class SearchHighlightTextBlock : TextBlock
    {
        public static readonly DependencyProperty SegmentsProperty =
            DependencyProperty.Register(
                nameof(Segments),
                typeof(IEnumerable<SearchResultSegment>),
                typeof(SearchHighlightTextBlock),
                new PropertyMetadata(null, OnSegmentsChanged));

        public IEnumerable<SearchResultSegment> Segments
        {
            get => (IEnumerable<SearchResultSegment>)GetValue(SegmentsProperty);
            set => SetValue(SegmentsProperty, value);
        }

        private static void OnSegmentsChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is SearchHighlightTextBlock textBlock)
            {
                textBlock.RenderSegments();
            }
        }

        private void RenderSegments()
        {
            Inlines.Clear();

            if (Segments == null)
            {
                return;
            }

            foreach (var segment in Segments)
            {
                var run = new Run(segment?.Text ?? string.Empty);
                if (segment?.IsMatch == true)
                {
                    run.FontWeight = FontWeights.Bold;
                }

                Inlines.Add(run);
            }
        }
    }
}

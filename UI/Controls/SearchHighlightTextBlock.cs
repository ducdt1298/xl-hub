using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using XlSpeedUp.Models;

namespace XlSpeedUp.UI.Controls
{
    public sealed class SearchHighlightTextBlock : RichTextBox
    {
        public static readonly DependencyProperty SegmentsProperty =
            DependencyProperty.Register(
                nameof(Segments),
                typeof(IEnumerable<SearchResultSegment>),
                typeof(SearchHighlightTextBlock),
                new PropertyMetadata(null, OnSegmentsChanged));

        public static readonly DependencyProperty IsValueTextSelectableProperty =
            DependencyProperty.Register(
                nameof(IsValueTextSelectable),
                typeof(bool),
                typeof(SearchHighlightTextBlock),
                new FrameworkPropertyMetadata(
                    false,
                    FrameworkPropertyMetadataOptions.BindsTwoWayByDefault,
                    OnIsValueTextSelectableChanged));

        public SearchHighlightTextBlock()
        {
            IsReadOnly = true;
            IsDocumentEnabled = false;
            IsTabStop = false;
            AcceptsReturn = false;
            BorderThickness = new Thickness(0);
            Background = Brushes.Transparent;
            Padding = new Thickness(0);
            HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden;
            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled;
            Document = new FlowDocument
            {
                PagePadding = new Thickness(0),
                PageWidth = 100000,
                ColumnWidth = 100000
            };
            ApplyValueTextSelectableState();
            PreviewMouseLeftButtonDown += SearchHighlightTextBlock_PreviewMouseLeftButtonDown;
            PreviewKeyDown += SearchHighlightTextBlock_PreviewKeyDown;
            LostKeyboardFocus += SearchHighlightTextBlock_LostKeyboardFocus;
        }

        public IEnumerable<SearchResultSegment> Segments
        {
            get => (IEnumerable<SearchResultSegment>)GetValue(SegmentsProperty);
            set => SetValue(SegmentsProperty, value);
        }

        public bool IsValueTextSelectable
        {
            get => (bool)GetValue(IsValueTextSelectableProperty);
            set => SetValue(IsValueTextSelectableProperty, value);
        }

        private static void OnSegmentsChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is SearchHighlightTextBlock textBlock)
            {
                textBlock.RenderSegments();
            }
        }

        private static void OnIsValueTextSelectableChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is SearchHighlightTextBlock textBlock)
            {
                textBlock.ApplyValueTextSelectableState();
            }
        }

        private void RenderSegments()
        {
            var paragraph = new Paragraph
            {
                Margin = new Thickness(0),
                TextAlignment = TextAlignment.Left
            };

            if (Segments == null)
            {
                Document.Blocks.Clear();
                Document.Blocks.Add(paragraph);
                return;
            }

            foreach (var segment in Segments)
            {
                var run = new Run(segment?.Text ?? string.Empty);
                if (segment?.IsMatch == true)
                {
                    run.FontWeight = FontWeights.Bold;
                }

                paragraph.Inlines.Add(run);
            }

            Document.Blocks.Clear();
            Document.Blocks.Add(paragraph);
        }

        private void SearchHighlightTextBlock_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (IsValueTextSelectable)
            {
                return;
            }

            if (e.Key != Key.Up && e.Key != Key.Down)
            {
                return;
            }

            var listView = FindAncestorListView();
            if (listView == null || listView.Items.Count == 0)
            {
                return;
            }

            var nextIndex = listView.SelectedIndex;
            if (nextIndex < 0)
            {
                nextIndex = e.Key == Key.Down ? 0 : listView.Items.Count - 1;
            }
            else if (e.Key == Key.Down)
            {
                nextIndex = nextIndex >= listView.Items.Count - 1 ? 0 : nextIndex + 1;
            }
            else
            {
                nextIndex = nextIndex <= 0 ? listView.Items.Count - 1 : nextIndex - 1;
            }

            listView.SelectedIndex = nextIndex;
            listView.ScrollIntoView(listView.SelectedItem);

            if (listView.ItemContainerGenerator.ContainerFromIndex(nextIndex) is ListViewItem item)
            {
                item.Focus();
            }

            e.Handled = true;
        }

        private void SearchHighlightTextBlock_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (IsValueTextSelectable)
            {
                return;
            }

            if (FindAncestorListView()?.ItemContainerGenerator.ContainerFromItem(DataContext) is ListViewItem item)
            {
                item.IsSelected = true;
                item.Focus();
            }

            if (e.ClickCount >= 2)
            {
                SetCurrentValue(IsValueTextSelectableProperty, true);
                Focus();
                Keyboard.Focus(this);
            }

            e.Handled = true;
        }

        private void SearchHighlightTextBlock_LostKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
        {
            if (IsValueTextSelectable)
            {
                SetCurrentValue(IsValueTextSelectableProperty, false);
            }
        }

        private void ApplyValueTextSelectableState()
        {
            Focusable = IsValueTextSelectable;
            IsTabStop = IsValueTextSelectable;
            Cursor = IsValueTextSelectable ? Cursors.IBeam : Cursors.Arrow;

            if (!IsValueTextSelectable)
            {
                Selection.Select(Document.ContentStart, Document.ContentStart);
            }
        }

        private ListView FindAncestorListView()
        {
            DependencyObject current = this;
            while (current != null)
            {
                if (current is ListView listView)
                {
                    return listView;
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

using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using XlHub.Models;

namespace XlHub.UI.Controls
{
    /// <summary>Event raised by the minimap carrying the target 1-based worksheet row (Y-only).</summary>
    internal sealed class MinimapRowEventArgs : EventArgs
    {
        public MinimapRowEventArgs(int row)
        {
            Row = row;
        }

        public int Row { get; }
    }

    /// <summary>
    /// Custom-rendered minimap surface (VS Code-style). Renders the sampled real cell fill/text
    /// colours and shape colours as a small picture of the sheet, scaled to the true vertical
    /// proportion (a short sheet only occupies the top), and supports Y-only click/drag scrolling.
    /// </summary>
    internal sealed class MinimapCanvas : FrameworkElement
    {
        private const double BandPixels = 6.0;

        public static readonly DependencyProperty ModelProperty = DependencyProperty.Register(
            nameof(Model),
            typeof(SheetMap),
            typeof(MinimapCanvas),
            new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender, OnModelChanged));

        public static readonly DependencyProperty ViewportProperty = DependencyProperty.Register(
            nameof(Viewport),
            typeof(SheetMapViewport?),
            typeof(MinimapCanvas),
            new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender));

        private static readonly Brush BackgroundBrush = CreateFrozenBrush(Color.FromRgb(0xFF, 0xFF, 0xFF));
        private static readonly Brush ViewportFillBrush = CreateFrozenBrush(Color.FromArgb(0x2A, 0x21, 0x73, 0x46));
        private static readonly Pen ViewportPen = CreateFrozenPen(Color.FromArgb(0xCC, 0x21, 0x73, 0x46), 1.2);
        private static readonly Pen HoverPen = CreateFrozenPen(Color.FromArgb(0x99, 0x21, 0x73, 0x46), 0.8);
        private static readonly Brush EmptyTextBrush = CreateFrozenBrush(Color.FromRgb(0x85, 0x85, 0x85));

        private WriteableBitmap _bitmap;
        private double? _hoverY;
        private bool _isDragging;
        private bool _dragMoved;

        public MinimapCanvas()
        {
            Focusable = false;
            ClipToBounds = true;
            // Nearest-neighbour keeps the cell colours crisp instead of blurring when scaled.
            RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.NearestNeighbor);
            RenderOptions.SetEdgeMode(this, EdgeMode.Aliased);
        }

        /// <summary>Continuous vertical scroll target while dragging (no selection change).</summary>
        public event EventHandler<MinimapRowEventArgs> ScrubRequested;

        /// <summary>Final jump on a plain click (scroll + select).</summary>
        public event EventHandler<MinimapRowEventArgs> JumpRequested;

        public SheetMap Model
        {
            get => (SheetMap)GetValue(ModelProperty);
            set => SetValue(ModelProperty, value);
        }

        public SheetMapViewport? Viewport
        {
            get => (SheetMapViewport?)GetValue(ViewportProperty);
            set => SetValue(ViewportProperty, value);
        }

        protected override void OnRender(DrawingContext drawingContext)
        {
            var width = ActualWidth;
            var height = ActualHeight;
            if (width <= 0 || height <= 0)
            {
                return;
            }

            drawingContext.DrawRectangle(BackgroundBrush, null, new Rect(0, 0, width, height));

            var map = Model;
            if (map == null || map.IsEmpty || _bitmap == null)
            {
                DrawEmptyState(drawingContext, map, width, height);
                return;
            }

            var contentHeight = ComputeContentHeight(map, height);

            // Draw the sheet picture at true vertical proportion (top-aligned).
            drawingContext.DrawImage(_bitmap, new Rect(0, 0, width, contentHeight));

            var gridHeight = Math.Max(1, map.GridHeight);
            if (Viewport is SheetMapViewport viewport)
            {
                var y = viewport.GridY / gridHeight * contentHeight;
                var h = Math.Max(2.0, viewport.Height / gridHeight * contentHeight);
                drawingContext.DrawRectangle(ViewportFillBrush, ViewportPen, new Rect(0, y, width, h));
            }

            if (_hoverY is double hoverY && hoverY >= 0 && hoverY <= contentHeight)
            {
                drawingContext.DrawLine(HoverPen, new Point(0, hoverY), new Point(width, hoverY));
            }
        }

        protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
        {
            base.OnMouseLeftButtonDown(e);

            if (!TryResolveRow(e.GetPosition(this), out var row))
            {
                return;
            }

            _isDragging = true;
            _dragMoved = false;
            CaptureMouse();
            ScrubRequested?.Invoke(this, new MinimapRowEventArgs(row));
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            _hoverY = e.GetPosition(this).Y;

            if (_isDragging && TryResolveRow(e.GetPosition(this), out var row))
            {
                _dragMoved = true;
                ScrubRequested?.Invoke(this, new MinimapRowEventArgs(row));
            }

            InvalidateVisual();
        }

        protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
        {
            base.OnMouseLeftButtonUp(e);

            if (!_isDragging)
            {
                return;
            }

            _isDragging = false;
            ReleaseMouseCapture();

            if (!_dragMoved && TryResolveRow(e.GetPosition(this), out var row))
            {
                JumpRequested?.Invoke(this, new MinimapRowEventArgs(row));
            }
        }

        protected override void OnMouseLeave(MouseEventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverY = null;
            InvalidateVisual();
        }

        private bool TryResolveRow(Point point, out int row)
        {
            row = 0;
            var map = Model;
            if (map == null || map.IsEmpty || ActualHeight <= 0)
            {
                return false;
            }

            var contentHeight = ComputeContentHeight(map, ActualHeight);
            if (contentHeight <= 0)
            {
                return false;
            }

            var clampedY = Math.Max(0, Math.Min(contentHeight, point.Y));
            var gridY = clampedY / contentHeight * map.GridHeight;
            row = map.GridToRow(gridY);
            return true;
        }

        private static double ComputeContentHeight(SheetMap map, double paneHeight)
        {
            return Math.Min(paneHeight, Math.Max(1, map.GridHeight) * BandPixels);
        }

        private static void OnModelChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            ((MinimapCanvas)d).RebuildBitmap(e.NewValue as SheetMap);
        }

        private void RebuildBitmap(SheetMap map)
        {
            if (map == null || map.IsEmpty || map.GridWidth <= 0 || map.GridHeight <= 0)
            {
                _bitmap = null;
                return;
            }

            var width = map.GridWidth;
            var height = map.GridHeight;
            var fill = map.FillArgb;
            var text = map.TextArgb;
            var shape = map.ShapeArgb;

            var pixels = new byte[width * height * 4];
            for (var i = 0; i < width * height; i++)
            {
                var fillArgb = fill != null && i < fill.Length ? fill[i] : 0;
                var textArgb = text != null && i < text.Length ? text[i] : 0;
                var shapeArgb = shape != null && i < shape.Length ? shape[i] : 0;

                int argb;
                if (shapeArgb != 0)
                {
                    argb = shapeArgb;
                }
                else if (textArgb != 0)
                {
                    var background = fillArgb != 0 ? fillArgb : unchecked((int)0xFFFFFFFF);
                    argb = Blend(background, textArgb, 0.72);
                }
                else if (fillArgb != 0)
                {
                    argb = fillArgb;
                }
                else
                {
                    argb = 0; // transparent → pane background shows through
                }

                var p = i * 4;
                pixels[p] = (byte)(argb & 0xFF);          // B
                pixels[p + 1] = (byte)((argb >> 8) & 0xFF); // G
                pixels[p + 2] = (byte)((argb >> 16) & 0xFF); // R
                pixels[p + 3] = (byte)((argb >> 24) & 0xFF); // A
            }

            var bitmap = new WriteableBitmap(width, height, 96, 96, PixelFormats.Bgra32, null);
            bitmap.WritePixels(new Int32Rect(0, 0, width, height), pixels, width * 4, 0);
            bitmap.Freeze();
            _bitmap = bitmap;
        }

        private static int Blend(int backgroundArgb, int foregroundArgb, double t)
        {
            var br = (backgroundArgb >> 16) & 0xFF;
            var bg = (backgroundArgb >> 8) & 0xFF;
            var bb = backgroundArgb & 0xFF;
            var fr = (foregroundArgb >> 16) & 0xFF;
            var fg = (foregroundArgb >> 8) & 0xFF;
            var fb = foregroundArgb & 0xFF;

            var r = (int)Math.Round(br * (1 - t) + fr * t);
            var g = (int)Math.Round(bg * (1 - t) + fg * t);
            var b = (int)Math.Round(bb * (1 - t) + fb * t);
            return unchecked((int)(0xFF000000u | (uint)(r << 16) | (uint)(g << 8) | (uint)b));
        }

        private void DrawEmptyState(DrawingContext drawingContext, SheetMap map, double width, double height)
        {
            var text = map == null ? "—" : "No data";
            var formatted = new FormattedText(
                text,
                System.Globalization.CultureInfo.CurrentUICulture,
                FlowDirection.LeftToRight,
                new Typeface("Segoe UI"),
                10,
                EmptyTextBrush,
                VisualTreeHelper.GetDpi(this).PixelsPerDip);

            var x = Math.Max(0, (width - formatted.Width) / 2);
            var y = Math.Max(0, (height - formatted.Height) / 2);
            drawingContext.DrawText(formatted, new Point(x, y));
        }

        private static Brush CreateFrozenBrush(Color color)
        {
            var brush = new SolidColorBrush(color);
            brush.Freeze();
            return brush;
        }

        private static Pen CreateFrozenPen(Color color, double thickness)
        {
            var pen = new Pen(CreateFrozenBrush(color), thickness);
            pen.Freeze();
            return pen;
        }
    }
}

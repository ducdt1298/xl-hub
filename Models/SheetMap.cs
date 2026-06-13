using System;

namespace XlHub.Models
{
    /// <summary>
    /// A rectangle in worksheet cell space (1-based row/column origin).
    /// </summary>
    internal readonly struct SheetRegionRect
    {
        public SheetRegionRect(int firstRow, int firstColumn, int rowCount, int columnCount)
        {
            FirstRow = firstRow;
            FirstColumn = firstColumn;
            RowCount = rowCount;
            ColumnCount = columnCount;
        }

        public int FirstRow { get; }
        public int FirstColumn { get; }
        public int RowCount { get; }
        public int ColumnCount { get; }
    }

    /// <summary>A worksheet rectangle carrying a sampled fill colour (ARGB), used for shapes.</summary>
    internal readonly struct SheetColorRect
    {
        public SheetColorRect(SheetRegionRect rect, int argb)
        {
            Rect = rect;
            Argb = argb;
        }

        public SheetRegionRect Rect { get; }
        public int Argb { get; }
    }

    /// <summary>
    /// Raw visible-window bounds in worksheet cell space plus the active sheet identity.
    /// Returned by cheap viewport-only polls.
    /// </summary>
    internal sealed class SheetViewportSample
    {
        public long RequestId { get; set; }
        public string WorkbookKey { get; set; }
        public string SheetName { get; set; }
        public int FirstRow { get; set; }
        public int FirstColumn { get; set; }
        public int RowCount { get; set; }
        public int ColumnCount { get; set; }
    }

    /// <summary>The visible row band expressed in minimap grid coordinates (full width).</summary>
    internal readonly struct SheetMapViewport
    {
        public SheetMapViewport(double gridY, double height)
        {
            GridY = gridY;
            Height = height;
        }

        public double GridY { get; }
        public double Height { get; }
    }

    /// <summary>
    /// Immutable snapshot of a worksheet's appearance, downsampled to a fixed grid. Each grid cell
    /// stores the actual sampled fill colour and text colour of the underlying cells (ARGB, 0 =
    /// none), plus a shape-colour overlay — rendered like a tiny picture of the sheet (VS Code
    /// minimap style). Pure data; holds no live COM references.
    /// </summary>
    internal sealed class SheetMap
    {
        public long RequestId { get; set; }

        public string WorkbookKey { get; set; }

        public string SheetName { get; set; }

        public int GridWidth { get; set; }

        public int GridHeight { get; set; }

        public int UsedFirstRow { get; set; } = 1;

        public int UsedFirstColumn { get; set; } = 1;

        public int UsedRowCount { get; set; }

        public int UsedColumnCount { get; set; }

        /// <summary>Per-grid-cell fill colour (ARGB, 0 = transparent), row-major, length GridWidth*GridHeight.</summary>
        public int[] FillArgb { get; set; }

        /// <summary>Per-grid-cell text colour (ARGB, 0 = no text), row-major.</summary>
        public int[] TextArgb { get; set; }

        /// <summary>Per-grid-cell shape overlay colour (ARGB, 0 = none), row-major.</summary>
        public int[] ShapeArgb { get; set; }

        public SheetMapViewport? Viewport { get; set; }

        public bool DataTruncated { get; set; }

        public bool ShapesTruncated { get; set; }

        public bool HasContent { get; set; }

        public bool IsEmpty => !HasContent;

        /// <summary>Maps a minimap grid Y coordinate to a 1-based worksheet row (Y-only navigation).</summary>
        public int GridToRow(double gridY)
        {
            var gh = Math.Max(1, GridHeight);
            var clampedY = Math.Max(0d, Math.Min(gh - 1, gridY));
            var rowOffset = (int)((clampedY + 0.5) / gh * Math.Max(1, UsedRowCount));
            return Math.Max(1, UsedFirstRow + rowOffset);
        }
    }
}

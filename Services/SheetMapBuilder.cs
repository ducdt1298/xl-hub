using System;
using System.Collections.Generic;
using XlHub.Models;

namespace XlHub.Services
{
    /// <summary>
    /// Pure managed (no COM) helpers for projecting worksheet geometry onto the minimap grid.
    /// The COM sampling layer (<c>ExcelInteropService</c>) reads real cell/shape colours at this
    /// grid's resolution and assembles the <see cref="SheetMap"/>.
    /// </summary>
    internal static class SheetMapBuilder
    {
        public const int MaxGridWidth = 48;
        public const int MaxGridHeight = 300;

        public static void ComputeGridSize(int usedRows, int usedColumns, out int gridWidth, out int gridHeight)
        {
            gridWidth = Clamp(usedColumns, 1, MaxGridWidth);
            gridHeight = Clamp(usedRows, 1, MaxGridHeight);
        }

        public static int[] BuildBoundaries(int origin, int count, int divisions)
        {
            var boundaries = new int[divisions + 1];
            for (var i = 0; i <= divisions; i++)
            {
                boundaries[i] = origin + (int)((long)i * count / divisions);
            }

            return boundaries;
        }

        /// <summary>Marks grid cells overlapped by any rectangle (used for "has text/data").</summary>
        public static bool[] RasterizeMask(
            IReadOnlyList<SheetRegionRect> rects,
            int[] columnStart,
            int[] rowStart,
            int gridWidth,
            int gridHeight)
        {
            var mask = new bool[gridWidth * gridHeight];
            if (rects == null)
            {
                return mask;
            }

            for (var i = 0; i < rects.Count; i++)
            {
                StampRect(rects[i], columnStart, rowStart, gridWidth, gridHeight, (index) => mask[index] = true);
            }

            return mask;
        }

        /// <summary>Paints grid cells covered by coloured rectangles (later rects overwrite earlier).</summary>
        public static int[] RasterizeColorRects(
            IReadOnlyList<SheetColorRect> rects,
            int[] columnStart,
            int[] rowStart,
            int gridWidth,
            int gridHeight)
        {
            var grid = new int[gridWidth * gridHeight];
            if (rects == null)
            {
                return grid;
            }

            for (var i = 0; i < rects.Count; i++)
            {
                var argb = rects[i].Argb;
                StampRect(rects[i].Rect, columnStart, rowStart, gridWidth, gridHeight, index => grid[index] = argb);
            }

            return grid;
        }

        public static SheetMapViewport ProjectViewport(SheetMap map, int visibleFirstRow, int visibleRowCount)
        {
            if (map == null)
            {
                throw new ArgumentNullException(nameof(map));
            }

            var firstRow = Math.Max(map.UsedFirstRow, visibleFirstRow);
            var lastRow = firstRow + Math.Max(1, visibleRowCount) - 1;

            var y1 = GridYForRow(map, firstRow);
            var y2 = GridYForRow(map, lastRow);

            var gridY = Math.Min(y1, y2);
            var height = Math.Abs(y2 - y1) + 1;
            return new SheetMapViewport(gridY, height);
        }

        public static int GridYForRow(SheetMap map, int row)
        {
            var value = (int)((long)(row - map.UsedFirstRow) * map.GridHeight / Math.Max(1, map.UsedRowCount));
            return Clamp(value, 0, Math.Max(1, map.GridHeight) - 1);
        }

        private static void StampRect(
            SheetRegionRect rect,
            int[] columnStart,
            int[] rowStart,
            int gridWidth,
            int gridHeight,
            Action<int> setCell)
        {
            if (rect.RowCount <= 0 || rect.ColumnCount <= 0)
            {
                return;
            }

            var firstColumn = columnStart[0];
            var firstRow = rowStart[0];
            var columnCount = columnStart[gridWidth] - firstColumn;
            var rowCount = rowStart[gridHeight] - firstRow;

            var c1 = rect.FirstColumn;
            var c2 = rect.FirstColumn + rect.ColumnCount - 1;
            var r1 = rect.FirstRow;
            var r2 = rect.FirstRow + rect.RowCount - 1;

            var gx1 = GridIndex(c1 - firstColumn, columnCount, gridWidth);
            var gx2 = GridIndex(c2 - firstColumn, columnCount, gridWidth);
            var gy1 = GridIndex(r1 - firstRow, rowCount, gridHeight);
            var gy2 = GridIndex(r2 - firstRow, rowCount, gridHeight);

            for (var gy = gy1; gy <= gy2; gy++)
            {
                var rowBase = gy * gridWidth;
                for (var gx = gx1; gx <= gx2; gx++)
                {
                    setCell(rowBase + gx);
                }
            }
        }

        private static int GridIndex(int offset, int span, int divisions)
        {
            if (offset < 0)
            {
                offset = 0;
            }

            var value = (int)((long)offset * divisions / Math.Max(1, span));
            return Clamp(value, 0, divisions - 1);
        }

        private static int Clamp(int value, int min, int max)
        {
            if (value < min)
            {
                return min;
            }

            return value > max ? max : value;
        }
    }
}

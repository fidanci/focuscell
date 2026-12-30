using System;
using static FocusCell.NativeMethods;

namespace FocusCell
{
    /// <summary>The rectangles of the crosshair, in screen pixels; an empty one is not drawn.</summary>
    internal struct Bands
    {
        /// <summary>The filled bands: the row left and right of the cell, the column above and below it.</summary>
        public RECT Left, Right, Top, Bottom;
        /// <summary>The whole row and the whole column across the cells area, cell included.</summary>
        public RECT Row, Column;
        /// <summary>The active cell, when both its row and its column are on screen.</summary>
        public RECT Cell;
        /// <summary>The cell's column letter and row number in the sheet's headings.</summary>
        public RECT ColumnHeading, RowHeading;
        /// <summary>The whole cells area on screen, once placed.</summary>
        public RECT Area;
    }

    /// <summary>
    /// The pixel arithmetic of the crosshair, kept apart from Excel and Windows so it can be tested
    /// on its own. <see cref="Geometry"/> gathers the inputs from Excel and calls these.
    /// </summary>
    internal static class Layout
    {
        /// <summary>
        /// Splits the active cell's row and column across the cells area, leaving the cell itself
        /// clear. When only the row (or only the column) is on screen, it gets one unbroken band.
        /// </summary>
        /// <param name="area">The cells area, worked out left to right.</param>
        /// <param name="x0">The cell's left edge, if <paramref name="columnShown"/>.</param>
        /// <param name="x1">The cell's right edge.</param>
        /// <param name="y0">The cell's top edge, if <paramref name="rowShown"/>.</param>
        /// <param name="y1">The cell's bottom edge.</param>
        public static Bands Split(RECT area, int x0, int x1, bool columnShown, int y0, int y1, bool rowShown)
        {
            if (columnShown) { x0 = Math.Max(x0, area.Left); x1 = Math.Min(x1, area.Right); columnShown = x1 > x0; }
            if (rowShown) { y0 = Math.Max(y0, area.Top); y1 = Math.Min(y1, area.Bottom); rowShown = y1 > y0; }

            var b = new Bands();
            if (rowShown) b.Row = new RECT(area.Left, y0, area.Right, y1);
            if (columnShown) b.Column = new RECT(x0, area.Top, x1, area.Bottom);
            if (rowShown && columnShown)
            {
                b.Cell = new RECT(x0, y0, x1, y1);
                b.Left = new RECT(area.Left, y0, x0, y1);
                b.Right = new RECT(x1, y0, area.Right, y1);
                b.Top = new RECT(x0, area.Top, x1, y0);
                b.Bottom = new RECT(x0, y1, x1, area.Bottom);
            }
            else if (rowShown)
            {
                b.Left = new RECT(area.Left, y0, area.Right, y1);
            }
            else if (columnShown)
            {
                b.Top = new RECT(x0, area.Top, x1, area.Bottom);
            }
            return b;
        }

        /// <summary>
        /// Moves the bands to the screen: mirrored across <paramref name="axis"/> for a right-to-left
        /// sheet, then cut to <paramref name="cells"/> (the cells area as it is on screen).
        /// </summary>
        public static Bands Place(Bands b, bool rightToLeft, int axis, RECT cells)
        {
            RECT Fit(RECT r) => r.IsEmpty ? default : (rightToLeft ? Mirror(r, axis) : r).Intersect(cells);
            return new Bands
            {
                Left = Fit(b.Left), Right = Fit(b.Right), Top = Fit(b.Top), Bottom = Fit(b.Bottom),
                Row = Fit(b.Row), Column = Fit(b.Column), Cell = Fit(b.Cell),
                Area = cells,
            };
        }

        /// <summary>
        /// The headings of the row and the column, from bands already on the screen: the column
        /// letter above the column band, up to the top of the grid window, and the row number beside
        /// the row band, on the left (on the right for a right-to-left sheet). With headings hidden the
        /// bands start at the window's edge and these come out empty. The headings reach the cells
        /// area, not the band, which may stop short of it (<see cref="Settings.DataOnly"/>).
        /// </summary>
        public static Bands Headings(Bands b, RECT client, bool rightToLeft)
        {
            if (!b.Column.IsEmpty)
                b.ColumnHeading = new RECT(b.Column.Left, client.Top, b.Column.Right, b.Area.Top);
            if (!b.Row.IsEmpty)
                b.RowHeading = rightToLeft
                    ? new RECT(b.Area.Right, b.Row.Top, client.Right, b.Row.Bottom)
                    : new RECT(client.Left, b.Row.Top, b.Area.Left, b.Row.Bottom);
            return b;
        }

        /// <summary>
        /// The Dim style: the parts of the cells area outside the row and the column, as up to four
        /// rectangles. With both shown these are the four corners; with one, the two sides of it.
        /// Nothing is dimmed when neither is on screen.
        /// </summary>
        public static RECT[] Dim(RECT area, RECT row, RECT column)
        {
            var parts = new RECT[4];
            if (area.IsEmpty) return parts;
            if (!row.IsEmpty && !column.IsEmpty)
            {
                parts[0] = new RECT(area.Left, area.Top, column.Left, row.Top);
                parts[1] = new RECT(column.Right, area.Top, area.Right, row.Top);
                parts[2] = new RECT(area.Left, row.Bottom, column.Left, area.Bottom);
                parts[3] = new RECT(column.Right, row.Bottom, area.Right, area.Bottom);
            }
            else if (!row.IsEmpty)
            {
                parts[0] = new RECT(area.Left, area.Top, area.Right, row.Top);
                parts[1] = new RECT(area.Left, row.Bottom, area.Right, area.Bottom);
            }
            else if (!column.IsEmpty)
            {
                parts[0] = new RECT(area.Left, area.Top, column.Left, area.Bottom);
                parts[1] = new RECT(column.Right, area.Top, area.Right, area.Bottom);
            }
            for (int i = 0; i < parts.Length; i++) parts[i] = parts[i].Intersect(area);
            return parts;
        }

        /// <summary>
        /// Where the column's header label goes: at the top of the column band, <paramref name="margin"/>
        /// pixels in from its left edge (its right edge on a right-to-left sheet). If it would cover the
        /// active cell, it goes just below the cell, or just above it when there is no room below.
        /// Empty when the column is not on screen.
        /// </summary>
        public static RECT ColumnLabel(Bands b, int width, int height, int margin, bool rightToLeft)
        {
            RECT column = b.Column;
            if (column.IsEmpty || width <= 0 || height <= 0) return default;
            int x = rightToLeft ? column.Right - margin - width : column.Left + margin;
            int y = column.Top + margin;
            if (Covers(new RECT(x, y, x + width, y + height), b.Cell))
                y = b.Cell.Bottom + margin + height <= b.Area.Bottom ? b.Cell.Bottom + margin : b.Cell.Top - margin - height;
            return KeepInside(new RECT(x, y, x + width, y + height), b.Area);
        }

        /// <summary>
        /// Where the row's header label goes: at the start of the row band, <paramref name="margin"/>
        /// pixels in from its left edge (its right edge on a right-to-left sheet), centered on the row.
        /// If it would cover the active cell, it goes just past the cell, or just before it when there
        /// is no room past it. Empty when the row is not on screen.
        /// </summary>
        public static RECT RowLabel(Bands b, int width, int height, int margin, bool rightToLeft)
        {
            RECT row = b.Row;
            if (row.IsEmpty || width <= 0 || height <= 0) return default;
            int y = row.Top + (row.Height - height) / 2;
            int x = rightToLeft ? row.Right - margin - width : row.Left + margin;
            RECT cell = b.Cell;
            if (Covers(new RECT(x, y, x + width, y + height), cell))
            {
                int after = rightToLeft ? cell.Left - margin - width : cell.Right + margin;
                int before = rightToLeft ? cell.Right + margin : cell.Left - margin - width;
                bool fits = after >= b.Area.Left && after + width <= b.Area.Right;
                x = fits ? after : before;
            }
            return KeepInside(new RECT(x, y, x + width, y + height), b.Area);
        }

        private static bool Covers(RECT label, RECT cell) => !cell.IsEmpty && !label.Intersect(cell).IsEmpty;

        /// <summary>Slides a rectangle into <paramref name="area"/>, then cuts what still does not fit.</summary>
        private static RECT KeepInside(RECT r, RECT area)
        {
            if (area.IsEmpty) return r;
            int dx = r.Right > area.Right ? area.Right - r.Right : 0;
            if (r.Left + dx < area.Left) dx = area.Left - r.Left;
            int dy = r.Bottom > area.Bottom ? area.Bottom - r.Bottom : 0;
            if (r.Top + dy < area.Top) dy = area.Top - r.Top;
            return new RECT(r.Left + dx, r.Top + dy, r.Right + dx, r.Bottom + dy).Intersect(area);
        }

        /// <summary>A rectangle grown by <paramref name="by"/> pixels on every side.</summary>
        public static RECT Inflate(RECT r, int by) => new RECT(r.Left - by, r.Top - by, r.Right + by, r.Bottom + by);

        /// <summary>
        /// The Lines style: two lines along the long edges of the row (top, bottom) and two along
        /// those of the column (left, right), each <paramref name="width"/> pixels inside the edge.
        /// Where they cross they box in the cell.
        /// </summary>
        public static RECT[] Lines(RECT row, RECT column, int width)
        {
            var lines = new RECT[4];
            if (!row.IsEmpty)
            {
                int w = Math.Min(width, row.Height / 2);
                lines[0] = new RECT(row.Left, row.Top, row.Right, row.Top + w);
                lines[1] = new RECT(row.Left, row.Bottom - w, row.Right, row.Bottom);
            }
            if (!column.IsEmpty)
            {
                int w = Math.Min(width, column.Width / 2);
                lines[2] = new RECT(column.Left, column.Top, column.Left + w, column.Bottom);
                lines[3] = new RECT(column.Right - w, column.Top, column.Right, column.Bottom);
            }
            return lines;
        }

        /// <summary>
        /// The edges of a rectangle as four strips of <paramref name="width"/> pixels inside it, in the
        /// order top, bottom, left, right. The side strips fit between the top and bottom ones.
        /// </summary>
        public static RECT[] Edges(RECT r, int width)
        {
            if (r.IsEmpty) return new RECT[4];
            int w = Math.Min(width, Math.Min(r.Width, r.Height) / 2);
            if (w <= 0) return new RECT[4];
            return new[]
            {
                new RECT(r.Left, r.Top, r.Right, r.Top + w),
                new RECT(r.Left, r.Bottom - w, r.Right, r.Bottom),
                new RECT(r.Left, r.Top + w, r.Left + w, r.Bottom - w),
                new RECT(r.Right - w, r.Top + w, r.Right, r.Bottom - w),
            };
        }

        /// <summary>Mirrors a rectangle across the vertical line x = axis / 2.</summary>
        public static RECT Mirror(RECT r, int axis) => new RECT(axis - r.Right, r.Top, axis - r.Left, r.Bottom);

        /// <summary>
        /// Takes one scroll bar off the cells area, along with the frame of <paramref name="gap"/>
        /// pixels Excel draws beside it. A vertical bar sits on either side of the grid; the cells
        /// also end where it ends. A horizontal bar lies along the bottom.
        /// </summary>
        public static RECT ClipToScrollBar(RECT cells, RECT client, RECT bar, int gap)
        {
            if (bar.Intersect(client).IsEmpty) return cells;
            if (bar.Height > bar.Width)
            {
                if (bar.Left - client.Left > client.Right - bar.Right) cells.Right = Math.Min(cells.Right, bar.Left - gap);
                else cells.Left = Math.Max(cells.Left, bar.Right + gap);
                cells.Bottom = Math.Min(cells.Bottom, bar.Bottom - gap);
            }
            else
            {
                cells.Bottom = Math.Min(cells.Bottom, bar.Top - gap);
            }
            return cells;
        }
    }
}

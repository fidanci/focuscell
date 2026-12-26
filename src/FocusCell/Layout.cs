using System;
using static FocusCell.NativeMethods;

namespace FocusCell
{
    /// <summary>The four rectangles of the crosshair, in screen pixels; an empty one is not drawn.</summary>
    internal struct Bands
    {
        public RECT Left, Right, Top, Bottom;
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
            if (rowShown && columnShown)
            {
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
            return new Bands { Left = Fit(b.Left), Right = Fit(b.Right), Top = Fit(b.Top), Bottom = Fit(b.Bottom) };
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

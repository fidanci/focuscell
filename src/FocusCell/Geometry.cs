using System;
using Excel = Microsoft.Office.Interop.Excel;
using static FocusCell.NativeMethods;

namespace FocusCell
{
    /// <summary>Screen-pixel layout of the crosshair for the active cell of one Excel window.</summary>
    internal struct Crosshair
    {
        public IntPtr Owner;
        public IntPtr Grid;
        public Bands Bands;
    }

    internal static class Geometry
    {
        private const int XlNormalView = 1;

        /// <summary>Returns false when there is nothing to draw (chart sheet, Page Layout view, no grid window).</summary>
        public static bool TryCompute(Excel.Window window, out Crosshair result)
        {
            result = default;
            if (window == null || (int)window.View != XlNormalView) return false;
            if (!(window.ActiveSheet is Excel.Worksheet sheet)) return false;
            bool rightToLeft = sheet.DisplayRightToLeft;

            IntPtr owner = (IntPtr)window.Hwnd;
            IntPtr grid = FindGridWindow(owner, window.Caption as string);
            if (grid == IntPtr.Zero) return false;
            RECT client = GetClientScreenRect(grid);

            Excel.Range cell = Target(window);
            if (cell == null) return false;
            int row = cell.Row, rows = cell.Rows.Count, col = cell.Column, cols = cell.Columns.Count;
            // A selection of whole columns or whole rows leaves nothing to show beyond itself: one band
            // would lie on the selection and the other would tint the whole sheet. The sheet size is
            // read only for a range that could reach it: no sheet has fewer than 65536 rows or 256
            // columns (Excel 97-2003 format).
            if ((rows >= 65536 && rows >= sheet.Rows.Count) || (cols >= 256 && cols >= sheet.Columns.Count)) return false;
            double left = (double)cell.Left, top = (double)cell.Top;
            double right = left + (double)cell.Width, bottom = top + (double)cell.Height;

            // Everything below is worked out left to right, as PointsToScreenPixelsX reports it even
            // for a right-to-left sheet; such a sheet is mirrored across the grid at the end.
            // The cells area: from the first visible cell of the top-left pane to the window's edge.
            Excel.Panes panes = window.Panes;
            Excel.Pane first = panes[1];
            Excel.Range firstRange = first.VisibleRange;
            int gridLeft = Math.Max(client.Left, first.PointsToScreenPixelsX((int)(double)firstRange.Left));
            int gridTop = Math.Max(client.Top, first.PointsToScreenPixelsY((int)(double)firstRange.Top));
            var area = new RECT(gridLeft, gridTop, client.Right, client.Bottom);

            // Find a pane that shows the cell's rows (for y) and one that shows its columns (for x).
            Excel.Pane rowPane = null, colPane = null;
            for (int i = 1; i <= panes.Count; i++)
            {
                Excel.Pane pane = panes[i];
                Excel.Range visible = pane.VisibleRange;
                if (rowPane == null && Overlaps(row, rows, visible.Row, visible.Rows.Count)) rowPane = pane;
                if (colPane == null && Overlaps(col, cols, visible.Column, visible.Columns.Count)) colPane = pane;
            }

            int y0 = 0, y1 = 0, x0 = 0, x1 = 0;
            if (rowPane != null)
            {
                y0 = rowPane.PointsToScreenPixelsY(PointsInt(top));
                y1 = rowPane.PointsToScreenPixelsY(PointsInt(bottom));
            }
            if (colPane != null)
            {
                x0 = colPane.PointsToScreenPixelsX(PointsInt(left));
                x1 = colPane.PointsToScreenPixelsX(PointsInt(right));
            }

            Bands bands = Layout.Split(area, x0, x1, colPane != null, y0, y1, rowPane != null);
            int axis = client.Left + client.Right;
            RECT cells = ClipToScrollBars(owner, client, rightToLeft ? Layout.Mirror(area, axis) : area);
            bands = Layout.Place(bands, rightToLeft, axis, cells);
            bands = Layout.Headings(bands, client, rightToLeft);

            result.Owner = owner;
            result.Grid = grid;
            result.Bands = bands;
            return true;
        }

        /// <summary>
        /// What the crosshair is drawn around: the active cell (its whole merged area), or with
        /// <see cref="Settings.WholeSelection"/> the selected range. A selection of several separate
        /// areas falls back to the active cell.
        /// </summary>
        private static Excel.Range Target(Excel.Window window)
        {
            if (Settings.WholeSelection)
            {
                Excel.Range selection = window.RangeSelection;
                if (selection != null && selection.Areas.Count == 1) return selection;
            }
            return window.ActiveCell?.MergeArea;
        }

        private static bool Overlaps(int start, int count, int visibleStart, int visibleCount) =>
            start < visibleStart + visibleCount && visibleStart < start + count;

        private static int PointsInt(double points) => (int)Math.Round(points);

        /// <summary>
        /// Excel draws a frame between the cells and the scroll bars, 3 pixels at 100% scaling
        /// (measured in Excel 365); the crosshair stops before it.
        /// </summary>
        private static readonly int FrameWidth = ScaleForScreen(3);

        /// <summary>The width of the lines of the Lines style and of the cell border: 2 pixels at 100%.</summary>
        public static readonly int LineWidth = ScaleForScreen(2);

        private static int ScaleForScreen(int pixels)
        {
            IntPtr dc = GetDC(IntPtr.Zero);
            int dpi = dc == IntPtr.Zero ? 96 : GetDeviceCaps(dc, LOGPIXELSX);
            if (dc != IntPtr.Zero) ReleaseDC(IntPtr.Zero, dc);
            return (pixels * dpi + 48) / 96;
        }

        /// <summary>
        /// Takes the scroll bars off the cells area. They are separate windows lying over the grid
        /// window's edges (Excel 2013+: NUIScrollbar; older: ScrollBar), on the right, or on the left
        /// of a right-to-left sheet, and along the bottom next to the sheet tabs.
        /// </summary>
        private static RECT ClipToScrollBars(IntPtr main, RECT client, RECT cells)
        {
            int gap = FrameWidth;
            var name = new System.Text.StringBuilder(32);
            EnumChildWindows(main, (h, _) =>
            {
                if (!IsWindowVisible(h)) return true;
                name.Length = 0;
                GetClassName(h, name, name.Capacity);
                string cls = name.ToString();
                if (cls != "NUIScrollbar" && cls != "ScrollBar") return true;
                if (GetWindowRect(h, out RECT bar)) cells = Layout.ClipToScrollBar(cells, client, bar, gap);
                return true;
            }, IntPtr.Zero);
            return cells;
        }

        /// <summary>
        /// The EXCEL7 grid window. Excel 2013+ gives each workbook window its own XLMAIN;
        /// Excel 2007/2010 keep all EXCEL7 children under one XLDESK, told apart by caption.
        /// </summary>
        private static IntPtr FindGridWindow(IntPtr main, string caption)
        {
            IntPtr desk = FindWindowEx(main, IntPtr.Zero, "XLDESK", null);
            if (desk == IntPtr.Zero) return IntPtr.Zero;
            IntPtr byCaption = caption == null ? IntPtr.Zero : FindWindowEx(desk, IntPtr.Zero, "EXCEL7", caption);
            return byCaption != IntPtr.Zero ? byCaption : FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null);
        }
    }
}

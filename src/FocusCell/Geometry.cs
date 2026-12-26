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
        public RECT Left, Right, Top, Bottom;
    }

    internal static class Geometry
    {
        private const int XlNormalView = 1;

        /// <summary>Returns false when there is nothing to draw (chart sheet, Page Layout view, no grid window).</summary>
        public static bool TryCompute(Excel.Window window, out Crosshair result)
        {
            result = default;
            if (window == null || (int)window.View != XlNormalView) return false;
            if (!(window.ActiveSheet is Excel.Worksheet)) return false;

            IntPtr owner = (IntPtr)window.Hwnd;
            IntPtr grid = FindGridWindow(owner, window.Caption as string);
            if (grid == IntPtr.Zero) return false;
            RECT client = GetClientScreenRect(grid);

            Excel.Range cell = window.ActiveCell?.MergeArea;
            if (cell == null) return false;
            int row = cell.Row, rows = cell.Rows.Count, col = cell.Column, cols = cell.Columns.Count;
            double left = (double)cell.Left, top = (double)cell.Top;
            double right = left + (double)cell.Width, bottom = top + (double)cell.Height;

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
                y0 = Math.Max(area.Top, rowPane.PointsToScreenPixelsY(PointsInt(top)));
                y1 = Math.Min(area.Bottom, rowPane.PointsToScreenPixelsY(PointsInt(bottom)));
            }
            if (colPane != null)
            {
                x0 = Math.Max(area.Left, colPane.PointsToScreenPixelsX(PointsInt(left)));
                x1 = Math.Min(area.Right, colPane.PointsToScreenPixelsX(PointsInt(right)));
            }

            result.Owner = owner;
            result.Grid = grid;
            if (rowPane != null && y1 > y0)
            {
                if (colPane != null && x1 > x0)
                {
                    result.Left = new RECT(area.Left, y0, x0, y1);
                    result.Right = new RECT(x1, y0, area.Right, y1);
                }
                else
                {
                    result.Left = new RECT(area.Left, y0, area.Right, y1);
                }
            }
            if (colPane != null && x1 > x0)
            {
                if (rowPane != null && y1 > y0)
                {
                    result.Top = new RECT(x0, area.Top, x1, y0);
                    result.Bottom = new RECT(x0, y1, x1, area.Bottom);
                }
                else
                {
                    result.Top = new RECT(x0, area.Top, x1, area.Bottom);
                }
            }
            return true;
        }

        private static bool Overlaps(int start, int count, int visibleStart, int visibleCount) =>
            start < visibleStart + visibleCount && visibleStart < start + count;

        private static int PointsInt(double points) => (int)Math.Round(points);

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

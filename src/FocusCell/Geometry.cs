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
        public bool RightToLeft;
        /// <summary>The header labels to show beside the row and the column; null for none.</summary>
        public string RowLabel, ColumnLabel;
        /// <summary>The pinned cell's row, column and cell, when one was asked for; empty where off screen.</summary>
        public Bands Pin;
    }

    internal static class Geometry
    {
        private const int XlNormalView = 1;

        /// <summary>
        /// Returns false when there is nothing to draw (chart sheet, Page Layout view, no grid window).
        /// With a <paramref name="pinRow"/> above 0 it also places that cell (<see cref="Crosshair.Pin"/>),
        /// with the same panes but none of the active cell's options (selection, data area, labels).
        /// </summary>
        public static bool TryCompute(Excel.Window window, int pinRow, int pinColumn, out Crosshair result)
        {
            result = default;
            if (window == null || (int)window.View != XlNormalView) return false;
            if (!(window.ActiveSheet is Excel.Worksheet sheet)) return false;
            bool rightToLeft = sheet.DisplayRightToLeft;

            IntPtr owner = (IntPtr)window.Hwnd;
            string caption = window.Caption as string;
            IntPtr grid = FindGridWindow(owner, caption);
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

            // Everything below is worked out left to right, as PointsToScreenPixelsX reports it even
            // for a right-to-left sheet; such a sheet is mirrored across the grid at the end.
            // The cells area: from the first visible cell of the top-left pane to the window's edge.
            Excel.Panes panes = window.Panes;
            Excel.Pane first = panes[1];
            Excel.Range firstRange = first.VisibleRange;
            int gridLeft = Math.Max(client.Left, first.PointsToScreenPixelsX((int)(double)firstRange.Left));
            int gridTop = Math.Max(client.Top, first.PointsToScreenPixelsY((int)(double)firstRange.Top));
            var area = new RECT(gridLeft, gridTop, client.Right, client.Bottom);

            int paneCount = panes.Count;
            var views = new PaneView[paneCount];
            for (int i = 0; i < paneCount; i++)
            {
                Excel.Pane pane = panes[i + 1];
                Excel.Range visible = pane.VisibleRange;
                views[i] = new PaneView
                {
                    Pane = pane, Row = visible.Row, Rows = visible.Rows.Count,
                    Column = visible.Column, Columns = visible.Columns.Count,
                };
            }
            string name = sheet.Name + "|" + caption;
            RECT bandArea = Settings.DataOnly && Settings.Style != HighlightStyle.Dim
                ? DataArea(sheet, name, cell, row, rows, col, cols, views, area)
                : area;
            if (Settings.HeaderLabels && FindBlock(name, cell, row, rows, col, cols))
                Labels(sheet, name, row, col, views, out result.RowLabel, out result.ColumnLabel);

            int axis = client.Left + client.Right;
            RECT cells = ClipToScrollBars(owner, client, rightToLeft ? Layout.Mirror(area, axis) : area);
            result.Bands = BandsOf(cell, row, rows, col, cols, views, bandArea, client, cells, rightToLeft);
            if (pinRow > 0)
            {
                Excel.Range pin = ((Excel.Range)sheet.Cells[pinRow, pinColumn]).MergeArea;
                result.Pin = BandsOf(pin, pin.Row, pin.Rows.Count, pin.Column, pin.Columns.Count,
                    views, area, client, cells, rightToLeft);
            }

            result.Owner = owner;
            result.Grid = grid;
            result.RightToLeft = rightToLeft;
            return true;
        }

        /// <summary>
        /// The bands of one range across <paramref name="bandArea"/>, placed on the screen. Its rows are
        /// placed (y) by a pane that shows them and its columns (x) by one that shows them; a range
        /// with neither on screen gets no bands, and its position is not read from Excel.
        /// </summary>
        private static Bands BandsOf(Excel.Range range, int row, int rows, int col, int cols, PaneView[] views,
            RECT bandArea, RECT client, RECT cells, bool rightToLeft)
        {
            Excel.Pane rowPane = null, colPane = null;
            foreach (var v in views)
            {
                if (rowPane == null && Overlaps(row, rows, v.Row, v.Rows)) rowPane = v.Pane;
                if (colPane == null && Overlaps(col, cols, v.Column, v.Columns)) colPane = v.Pane;
            }
            int y0 = 0, y1 = 0, x0 = 0, x1 = 0;
            if (rowPane != null)
            {
                double top = (double)range.Top;
                y0 = rowPane.PointsToScreenPixelsY(PointsInt(top));
                y1 = rowPane.PointsToScreenPixelsY(PointsInt(top + (double)range.Height));
            }
            if (colPane != null)
            {
                double left = (double)range.Left;
                x0 = colPane.PointsToScreenPixelsX(PointsInt(left));
                x1 = colPane.PointsToScreenPixelsX(PointsInt(left + (double)range.Width));
            }

            Bands bands = Layout.Split(bandArea, x0, x1, colPane != null, y0, y1, rowPane != null);
            bands = Layout.Place(bands, rightToLeft, client.Left + client.Right, cells);
            return Layout.Headings(bands, client, rightToLeft);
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

        private struct PaneView
        {
            public Excel.Pane Pane;
            public int Row, Rows, Column, Columns;
        }

        // The bounds of the block of data last found, reused while the active cell stays inside it
        // and no cell has changed: finding it again costs more than the rest of a refresh. Only the
        // numbers are kept, so no Excel object outlives the refresh. Shared by DataOnly and the
        // header labels.
        private static bool _dataKnown;
        private static int _dataRow, _dataRows, _dataColumn, _dataColumns;
        // The block's header row and the column its rows are named in; 0 for none.
        private static int _headerRow, _labelColumn;
        private static string _dataSheet;

        // The header labels last read, by sheet and cell, so a refresh that has not moved the cell
        // reads no text from Excel.
        private static string _rowLabelKey, _rowLabel, _columnLabelKey, _columnLabel;

        /// <summary>A cell was edited, cut or pasted: the block of data and its labels may have changed.</summary>
        public static void DataChanged()
        {
            _dataKnown = false;
            _rowLabelKey = _columnLabelKey = null;
        }

        /// <summary>
        /// Finds the block of data around the highlighted cell or range, unless the one last found
        /// still holds it: its table if it is in one, otherwise the cells around it up to the first
        /// empty row and column (CurrentRegion). A CurrentRegion's header row is its first row, when
        /// it has more than one. Its rows are named in its first column, when it has more than one.
        /// </summary>
        private static bool FindBlock(string name, Excel.Range target, int row, int rows, int col, int cols)
        {
            if (_dataKnown && name == _dataSheet &&
                row >= _dataRow && row < _dataRow + _dataRows && col >= _dataColumn && col < _dataColumn + _dataColumns)
                return true;
            _dataKnown = false;
            Excel.Range first = rows == 1 && cols == 1 ? target : (Excel.Range)target.Cells[1, 1];
            Excel.ListObject table = first.ListObject;
            Excel.Range found = table?.Range ?? first.CurrentRegion;
            if (found == null) return false;
            _dataRow = found.Row; _dataRows = found.Rows.Count;
            _dataColumn = found.Column; _dataColumns = found.Columns.Count;
            // In a table Excel itself writes the headers over the column letters once they scroll
            // away, so a table gets no column label.
            _headerRow = table == null && _dataRows > 1 ? _dataRow : 0;
            _labelColumn = _dataColumns > 1 ? _dataColumn : 0;
            _dataSheet = name;
            _dataKnown = true;
            return true;
        }

        /// <summary>
        /// The header labels (<see cref="Settings.HeaderLabels"/>) of the active cell: the text of its
        /// column's header and of the cell that names its row. Each is given only while that header
        /// is off screen in every pane, so it says something the screen does not; null otherwise,
        /// or when the block has no header row or naming column, or the cell is in it.
        /// </summary>
        private static void Labels(Excel.Worksheet sheet, string name, int row, int col, PaneView[] views,
            out string rowLabel, out string columnLabel)
        {
            rowLabel = columnLabel = null;
            if (_headerRow > 0 && row > _headerRow && Settings.Mode != HighlightMode.Row && !RowOnScreen(_headerRow, views))
                columnLabel = LabelText(sheet, _headerRow, col, name, ref _columnLabelKey, ref _columnLabel);
            if (_labelColumn > 0 && col != _labelColumn && Settings.Mode != HighlightMode.Column && !ColumnOnScreen(_labelColumn, views))
                rowLabel = LabelText(sheet, row, _labelColumn, name, ref _rowLabelKey, ref _rowLabel);
        }

        /// <summary>A cell's text as shown (the first cell's, if it is merged); empty text gives null.</summary>
        private static string LabelText(Excel.Worksheet sheet, int row, int col, string name, ref string key, ref string text)
        {
            string here = name + "|" + row + "|" + col;
            if (here != key)
            {
                var cell = (Excel.Range)sheet.Cells[row, col];
                if (cell.MergeCells is bool merged && merged) cell = (Excel.Range)cell.MergeArea.Cells[1, 1];
                string s = (cell.Text as string)?.Trim();
                // A column too narrow for its text shows ####; take the value itself then.
                if (s != null && s.Length > 0 && s.Trim('#').Length == 0) s = Convert.ToString(cell.Value2)?.Trim();
                text = string.IsNullOrEmpty(s) ? null : s;
                key = here;
            }
            return text;
        }

        private static bool RowOnScreen(int row, PaneView[] views)
        {
            foreach (var v in views) if (row >= v.Row && row < v.Row + v.Rows) return true;
            return false;
        }

        private static bool ColumnOnScreen(int col, PaneView[] views)
        {
            foreach (var v in views) if (col >= v.Column && col < v.Column + v.Columns) return true;
            return false;
        }

        /// <summary>
        /// The cells area cut to the block of data around the highlighted cell or range
        /// (<see cref="Settings.DataOnly"/>), widened to the highlighted range. A side whose edge is
        /// not on screen stays at the window's edge. A cell with nothing around it keeps the whole area.
        /// </summary>
        private static RECT DataArea(Excel.Worksheet sheet, string name, Excel.Range target,
            int row, int rows, int col, int cols, PaneView[] views, RECT area)
        {
            if (!FindBlock(name, target, row, rows, col, cols)) return area;
            if (_dataRows * (long)_dataColumns <= 1) return area;

            // Widen to the highlighted range (a whole selection may reach past the data).
            int r0 = Math.Min(_dataRow, row), c0 = Math.Min(_dataColumn, col);
            int r1 = Math.Max(_dataRow + _dataRows, row + rows) - 1;
            int c1 = Math.Max(_dataColumn + _dataColumns, col + cols) - 1;
            Excel.Range cells = sheet.Range[sheet.Cells[r0, c0], sheet.Cells[r1, c1]];
            double left = (double)cells.Left, top = (double)cells.Top;
            double right = left + (double)cells.Width, bottom = top + (double)cells.Height;

            RECT clipped = area;
            foreach (var v in views)
            {
                if (r0 >= v.Row && r0 < v.Row + v.Rows) clipped.Top = Math.Max(area.Top, v.Pane.PointsToScreenPixelsY(PointsInt(top)));
                if (r1 >= v.Row && r1 < v.Row + v.Rows) clipped.Bottom = Math.Min(area.Bottom, v.Pane.PointsToScreenPixelsY(PointsInt(bottom)));
                if (c0 >= v.Column && c0 < v.Column + v.Columns) clipped.Left = Math.Max(area.Left, v.Pane.PointsToScreenPixelsX(PointsInt(left)));
                if (c1 >= v.Column && c1 < v.Column + v.Columns) clipped.Right = Math.Min(area.Right, v.Pane.PointsToScreenPixelsX(PointsInt(right)));
            }
            return clipped.IsEmpty ? area : clipped;
        }

        private static bool Overlaps(int start, int count, int visibleStart, int visibleCount) =>
            start < visibleStart + visibleCount && visibleStart < start + count;

        private static int PointsInt(double points) => (int)Math.Round(points);

        // Declared before the sizes below: static fields start in this order.
        private static readonly int Dpi = ReadDpi();

        /// <summary>
        /// Excel draws a frame between the cells and the scroll bars, 3 pixels at 100% scaling
        /// (measured in Excel 365); the crosshair stops before it.
        /// </summary>
        private static readonly int FrameWidth = ScaleForScreen(3);

        /// <summary>The width of the lines of the Lines style and of the cell border: 2, 4 or 6 pixels at 100%.</summary>
        public static int LineWidth => ScaleForScreen(2 + 2 * (int)Settings.Thickness);

        private static int ReadDpi()
        {
            IntPtr dc = GetDC(IntPtr.Zero);
            int dpi = dc == IntPtr.Zero ? 96 : GetDeviceCaps(dc, LOGPIXELSX);
            if (dc != IntPtr.Zero) ReleaseDC(IntPtr.Zero, dc);
            return dpi;
        }

        public static int ScaleForScreen(int pixels) => (pixels * Dpi + 48) / 96;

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

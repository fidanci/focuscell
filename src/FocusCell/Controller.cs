using System;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using static FocusCell.NativeMethods;

namespace FocusCell
{
    /// <summary>Listens to Excel and keeps the overlay on the active cell. All calls run on Excel's main thread.</summary>
    internal sealed class Controller : IDisposable
    {
        public static Controller Instance { get; private set; }

        private readonly Excel.Application _app;
        private readonly Overlay _overlay = new Overlay();
        private readonly WindowWatcher _watcher;

        private Controller(Excel.Application app)
        {
            _app = app;
            _watcher = new WindowWatcher(Refresh, Poll);
            ApplyColors();
            _app.SheetSelectionChange += OnSelectionChange;
            _app.SheetActivate += OnSheetEvent;
            _app.WindowActivate += OnWindowActivate;
            _app.WindowResize += OnWindowEvent;
            // At startup the add-in loads before any workbook window exists; draw once one appears.
            _app.WorkbookOpen += OnWorkbookEvent;
            ((Excel.AppEvents_Event)_app).NewWorkbook += OnWorkbookEvent;
            _app.WorkbookActivate += OnWorkbookEvent;
            _app.WorkbookBeforeSave += OnBeforeSave;
            _app.WorkbookAfterSave += OnAfterSave;
        }

        public static void Start(Excel.Application app)
        {
            if (Instance != null) return;
            Log.Write("Controller.Start");
            Instance = new Controller(app);
            Instance.ApplyShortcut();
            Instance.Refresh();
        }

        public static void Stop()
        {
            Log.Write("Controller.Stop instance=" + (Instance != null));
            if (Instance == null) return;
            Instance.Dispose();
            Instance = null;
            // Release every COM reference still waiting for the finalizer (ranges, panes, windows);
            // Excel does not exit while any remain.
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        private const string ShortcutKey = "^+q"; // Ctrl+Shift+Q
        private bool _shortcutAssigned;

        /// <summary>Assigns or releases Ctrl+Shift+Q to match the setting.</summary>
        public void ApplyShortcut()
        {
            if (Settings.Shortcut == _shortcutAssigned) return;
            try
            {
                if (Settings.Shortcut) _app.OnKey(ShortcutKey, "FocusCell.Toggle");
                else _app.OnKey(ShortcutKey); // back to Excel's own behavior
                _shortcutAssigned = Settings.Shortcut;
            }
            catch (COMException)
            {
                // Excel refuses OnKey while busy (e.g. editing a cell); the next settings change retries.
            }
        }

        // Overlay windows: 0-3 the filled bands (left, right, above, below), 4-7 the lines (row top,
        // row bottom, column left, column right), 8-11 the cell border (top, bottom, left, right),
        // 12-13 the headings (column letter, row number).
        private const int FillWindows = 0, LineWindows = 4, BorderWindows = 8, HeadingWindows = 12;

        /// <summary>
        /// The row is drawn in the highlight color, the column in the column color. Lines and the cell
        /// border are only 2 pixels wide, so they get at least 160/255 opacity to stay visible.
        /// The border's top and bottom follow the row, its sides the column, unless only one is shown.
        /// </summary>
        private void ApplyColors()
        {
            int row = Settings.Color, column = Settings.EffectiveColumnColor;
            byte fill = Settings.Alpha;
            byte line = (byte)Math.Min(255, Math.Max(fill * 3, 160));
            int borderH = Settings.Mode == HighlightMode.Column ? column : row;
            int borderV = Settings.Mode == HighlightMode.Row ? row : column;
            // Headings are gray, so a fill-strength tint hardly shows there; they get twice as much.
            byte heading = (byte)Math.Min(255, Math.Max(fill * 2, 90));
            int[] colors = { row, row, column, column, row, row, column, column, borderH, borderH, borderV, borderV, column, row };
            for (int i = 0; i < Overlay.Count; i++)
                _overlay.SetColor(i, colors[i], i < LineWindows ? fill : i < HeadingWindows ? line : heading);
        }

        /// <summary>Applies changed settings (color, opacity, mode, on/off) to the overlay.</summary>
        public void ApplySettings()
        {
            _offHereStale = true; // the off lists may have changed
            ApplyColors();
            ApplyShortcut();
            Refresh();
        }

        public void Refresh()
        {
            if (!Settings.Enabled || (Settings.SearchOnly && !(_findOpen = FindDialogOpen())))
            {
                _overlay.Hide();
                return;
            }
#if DEBUG
            var sw = System.Diagnostics.Stopwatch.StartNew();
#endif
            Crosshair c = default;
            try
            {
                Excel.Window window = _app.ActiveWindow;
                if (_offHereStale)
                {
                    _offHere = IsOffHere(window);
                    _offHereStale = false;
                }
                bool ok = !_offHere && Geometry.TryCompute(window, out c);
#if DEBUG
                double tGeo = sw.Elapsed.TotalMilliseconds;
#endif
                if (ok)
                {
                    _watcher.Watch(c.Owner, c.Grid);
                    _overlay.Show(c.Owner, Rectangles(c.Bands));
                }
                else
                    _overlay.Hide();
#if DEBUG
                Log.Write($"refresh ok={ok} geo={tGeo:F3}ms total={sw.Elapsed.TotalMilliseconds:F3}ms");
#endif
            }
            catch (COMException e)
            {
                Log.Write("refresh COMException " + e.Message);
                // Excel is busy (a dialog, a macro): the cell has not moved, so leave the crosshair as it is.
            }
        }

        /// <summary>One rectangle per overlay window for the current style, mode and cell border.</summary>
        private static RECT[] Rectangles(Bands b)
        {
            bool row = Settings.Mode != HighlightMode.Column;
            bool column = Settings.Mode != HighlightMode.Row;
            var rects = new RECT[Overlay.Count];
            if (Settings.Style == HighlightStyle.Fill)
            {
                if (row) { rects[FillWindows] = b.Left; rects[FillWindows + 1] = b.Right; }
                if (column) { rects[FillWindows + 2] = b.Top; rects[FillWindows + 3] = b.Bottom; }
            }
            else
            {
                RECT[] lines = Layout.Lines(row ? b.Row : default, column ? b.Column : default, Geometry.LineWidth);
                Array.Copy(lines, 0, rects, LineWindows, 4);
            }
            if (Settings.CellBorder)
                Array.Copy(Layout.Edges(b.Cell, Geometry.LineWidth), 0, rects, BorderWindows, 4);
            if (Settings.Headings)
            {
                if (column) rects[HeadingWindows] = b.ColumnHeading;
                if (row) rects[HeadingWindows + 1] = b.RowHeading;
            }
            return rects;
        }

        private int _scrollRow, _scrollColumn;
        private double _zoom;

        /// <summary>
        /// Four times a second, while Excel is the foreground app: redraws if the window scrolled or
        /// zoomed with no input to show for it (a macro, another program). Three property reads; the
        /// full refresh runs only on a change.
        /// </summary>
        private void Poll()
        {
            if (!Settings.Enabled) return;
            GetWindowThreadProcessId(GetForegroundWindow(), out int process);
            if (process != _processId) return;
            if (Settings.SearchOnly)
            {
                // Opening or closing Find and Replace raises no event; notice it here.
                bool open = FindDialogOpen();
                if (open != _findOpen) { _findOpen = open; Refresh(); return; }
                if (!open) return;
            }
            try
            {
                Excel.Window window = _app.ActiveWindow;
                if (window == null) return;
                int row = window.ScrollRow, column = window.ScrollColumn;
                double zoom = Convert.ToDouble(window.Zoom);
                if (row == _scrollRow && column == _scrollColumn && zoom == _zoom) return;
                _scrollRow = row;
                _scrollColumn = column;
                _zoom = zoom;
                Refresh();
            }
            catch (COMException)
            {
                // Busy (a dialog, cell editing): try again on the next tick.
            }
        }

        private bool _findOpen;

        /// <summary>
        /// True while Excel's Find and Replace dialog is open. Excel's built-in dialogs share the
        /// window class bosa_sdm_XL9; Find and Replace is the one that stays open beside the sheet
        /// (modeless), so its owner window is enabled, while a modal dialog such as Go To disables it.
        /// </summary>
        private static bool FindDialogOpen()
        {
            for (IntPtr h = FindWindowEx(IntPtr.Zero, IntPtr.Zero, "bosa_sdm_XL9", null); h != IntPtr.Zero;
                 h = FindWindowEx(IntPtr.Zero, h, "bosa_sdm_XL9", null))
            {
                if (!IsWindowVisible(h)) continue;
                GetWindowThreadProcessId(h, out int process);
                if (process != _processId) continue;
                IntPtr owner = GetWindow(h, GW_OWNER);
                if (owner != IntPtr.Zero && IsWindowEnabled(owner)) return true;
            }
            return false;
        }

        private static readonly int _processId = System.Diagnostics.Process.GetCurrentProcess().Id;

        // Whether the highlight is off for the active sheet. Looking it up takes four object-model
        // calls, which would double the time of a refresh, so it is redone only after something that
        // can change the active sheet or the off lists.
        private bool _offHere, _offHereStale = true;

        /// <summary>True if the user turned the highlight off for the window's sheet or workbook.</summary>
        private static bool IsOffHere(Excel.Window window) =>
            TryGetSheet(window, out Excel.Workbook book, out string sheet) && Exclusions.Current.IsOff(book.FullName, sheet);

        /// <summary>The active worksheet and its workbook; false for none (no window, a chart sheet).</summary>
        public bool TryGetActiveSheet(out Excel.Workbook book, out string sheet) => TryGetSheet(_app.ActiveWindow, out book, out sheet);

        private static bool TryGetSheet(Excel.Window window, out Excel.Workbook book, out string sheet)
        {
            book = null;
            sheet = null;
            if (!(window?.ActiveSheet is Excel.Worksheet ws)) return false;
            book = ws.Parent as Excel.Workbook;
            sheet = ws.Name;
            return book != null;
        }

        private void OnSelectionChange(object sheet, Excel.Range target) => Refresh();
        private void OnSheetEvent(object sheet) { ActiveSheetChanged(); Refresh(); }
        private void OnWindowActivate(Excel.Workbook book, Excel.Window window) { ActiveSheetChanged(); Refresh(); }
        private void OnWindowEvent(Excel.Workbook book, Excel.Window window) => Refresh();
        private void OnWorkbookEvent(Excel.Workbook book) { ActiveSheetChanged(); _watcher.Signal(); }

        private void ActiveSheetChanged()
        {
            _offHereStale = true;
            Ribbon.InvalidateExclusions();
        }

        // Save As gives the workbook a new full name; its off list goes with it.
        private string _savingFrom;
        private bool _savingFromSaved;

        private void OnBeforeSave(Excel.Workbook book, bool saveAsUI, ref bool cancel)
        {
            _savingFrom = book.FullName;
            _savingFromSaved = book.Path.Length > 0;
        }

        private void OnAfterSave(Excel.Workbook book, bool success)
        {
            if (success && _savingFrom != null) Exclusions.Current.CopyOnSaveAs(_savingFrom, _savingFromSaved, book.FullName);
            _savingFrom = null;
            ActiveSheetChanged();
        }

        public void Dispose()
        {
            if (_shortcutAssigned)
            {
                try { _app.OnKey(ShortcutKey); } catch (COMException) { }
            }
            _app.SheetSelectionChange -= OnSelectionChange;
            _app.SheetActivate -= OnSheetEvent;
            _app.WindowActivate -= OnWindowEvent;
            _app.WindowResize -= OnWindowEvent;
            _app.WorkbookOpen -= OnWorkbookEvent;
            ((Excel.AppEvents_Event)_app).NewWorkbook -= OnWorkbookEvent;
            _app.WorkbookActivate -= OnWorkbookEvent;
            _watcher.Dispose();
            _overlay.Dispose();
        }
    }
}

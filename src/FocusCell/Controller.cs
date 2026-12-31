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
            _app.SheetChange += OnSheetChange;
            _flashTimer.Tick += (s, e) => FlashStep();
        }

        public static void Start(Excel.Application app)
        {
            if (Instance != null) return;
            Log.Write("Controller.Start");
            Instance = new Controller(app);
            Instance.ApplyShortcut();
            Instance.ApplyHistoryKeys();
            Instance.RememberActiveCell();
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

        /// <summary>Excel's OnKey code of each shortcut: ^ Ctrl, + Shift.</summary>
        private static string KeyCode(ShortcutKey key)
        {
            switch (key)
            {
                case ShortcutKey.CtrlShiftQ: return "^+q";
                case ShortcutKey.CtrlShiftH: return "^+h";
                case ShortcutKey.CtrlShiftY: return "^+y";
                default: return null;
            }
        }

        // While a shortcut is chosen these two also work: Ctrl+Shift+M (mode) and Ctrl+Shift+C (color).
        private const string NextModeKey = "^+m", NextColorKey = "^+c";
        private ShortcutKey _assigned;

        /// <summary>Assigns the chosen shortcut, and the two that go with it, and releases the previous one.</summary>
        public void ApplyShortcut()
        {
            if (Settings.Shortcut == _assigned) return;
            try
            {
                if (_assigned != ShortcutKey.None) ReleaseKeys();
                string key = KeyCode(Settings.Shortcut);
                if (key != null)
                {
                    _app.OnKey(key, "FocusCell.Toggle");
                    _app.OnKey(NextModeKey, "FocusCell.NextMode");
                    _app.OnKey(NextColorKey, "FocusCell.NextColor");
                }
                _assigned = Settings.Shortcut;
            }
            catch (COMException)
            {
                // Excel refuses OnKey while busy (e.g. editing a cell); the next settings change retries.
            }
        }

        // Alt+Left and Alt+Right go back and forward in the jump history, while chosen.
        private const string BackKey = "%{LEFT}", ForwardKey = "%{RIGHT}";
        private bool _historyKeys;

        /// <summary>Assigns or releases Alt+Left and Alt+Right as the settings say.</summary>
        public void ApplyHistoryKeys()
        {
            if (Settings.HistoryKeys == _historyKeys) return;
            try
            {
                if (Settings.HistoryKeys)
                {
                    _app.OnKey(BackKey, "FocusCell.Back");
                    _app.OnKey(ForwardKey, "FocusCell.Forward");
                }
                else
                {
                    _app.OnKey(BackKey);
                    _app.OnKey(ForwardKey);
                }
                _historyKeys = Settings.HistoryKeys;
            }
            catch (COMException)
            {
                // Excel refuses OnKey while busy; the next settings change retries.
            }
        }

        /// <summary>Gives the keys back to Excel's own behavior.</summary>
        private void ReleaseKeys()
        {
            _app.OnKey(KeyCode(_assigned));
            _app.OnKey(NextModeKey);
            _app.OnKey(NextColorKey);
            _assigned = ShortcutKey.None;
        }

        // Overlay windows: 0-3 the filled bands (left, right, above, below), 4-7 the lines (row top,
        // row bottom, column left, column right), 8-11 the cell border (top, bottom, left, right),
        // 12-13 the headings (column letter, row number), 14-17 the flash ring (top, bottom, left,
        // right), 18-21 the pinned cell's lines (row top, row bottom, column left, column right),
        // 22-25 the pinned cell's border. The Dim style puts the four corners outside the row and
        // the column in 0-3.
        private const int FillWindows = 0, LineWindows = 4, BorderWindows = 8, HeadingWindows = 12, RingWindows = 14,
            PinLineWindows = 18, PinBorderWindows = 22;

        // The pinned cell is drawn in orange, or in blue when the row itself is orange.
        private const int PinColor = 0xFF8C00, PinColorOnOrange = 0x0078D4;

        /// <summary>The pinned cell's color beside a row drawn in <paramref name="row"/>.</summary>
        public static int PinColorFor(int row) => row == PinColor ? PinColorOnOrange : PinColor;

        // A color shown instead of the saved ones while a color dialog previews it; None when not.
        private int _previewRow = SheetColors.None, _previewColumn = SheetColors.None;
        // The active sheet's own color (SheetColors), or None.
        private int _sheetColor = SheetColors.None;

        /// <summary>
        /// The row is drawn in the highlight color, the column in the column color; a sheet with its
        /// own color uses it for both. Lines and the cell border are thin, so they get at least
        /// 160/255 opacity to stay visible. The border's top and bottom follow the row, its sides the
        /// column, unless only one is shown. The Dim style darkens with black; the flash ring is
        /// drawn at full strength and faded as a whole.
        /// </summary>
        private void ApplyColors()
        {
            int row = RowColor, column = ColumnColor;
            byte fill = Settings.Alpha;
            byte line = (byte)Math.Min(255, Math.Max(fill * 3, 160));
            int borderH = Settings.Mode == HighlightMode.Column ? column : row;
            int borderV = Settings.Mode == HighlightMode.Row ? row : column;
            // Headings are gray, so a fill-strength tint hardly shows there; they get twice as much.
            byte heading = (byte)Math.Min(255, Math.Max(fill * 2, 90));
            bool dim = Settings.Style == HighlightStyle.Dim;
            int[] colors =
            {
                row, row, column, column, row, row, column, column, borderH, borderH, borderV, borderV, column, row,
                borderH, borderH, borderV, borderV,
            };
            int pin = PinColorFor(row);
            for (int i = 0; i < Overlay.Count; i++)
            {
                if (i >= PinLineWindows) { _overlay.SetColor(i, pin, line); continue; }
                byte alpha = i < LineWindows ? fill : i < HeadingWindows ? line : i < RingWindows ? heading : (byte)255;
                _overlay.SetColor(i, i < LineWindows && dim ? 0 : colors[i], alpha);
            }
        }

        /// <summary>The row's color now: a previewed one, the sheet's own, or the saved one.</summary>
        private int RowColor =>
            _previewRow != SheetColors.None ? _previewRow : _sheetColor != SheetColors.None ? _sheetColor : Settings.Color;

        /// <summary>The column's color now: a previewed one, the sheet's own, or the saved one.</summary>
        private int ColumnColor =>
            _previewColumn != SheetColors.None ? _previewColumn : _sheetColor != SheetColors.None ? _sheetColor : Settings.EffectiveColumnColor;

        /// <summary>Shows these colors (None: the saved one) until <see cref="EndPreview"/>, without saving them.</summary>
        public void Preview(int row, int column)
        {
            _previewRow = row;
            _previewColumn = column;
            ApplyColors();
            // The labels take the previewed colors too; redrawn from the last crosshair, with no call to Excel.
            if (_owner != IntPtr.Zero && Settings.HeaderLabels)
            {
                _labels = LabelRectangles(_crosshair);
                RedrawLast();
            }
        }

        public void EndPreview() => Preview(SheetColors.None, SheetColors.None);

        /// <summary>Applies changed settings (color, opacity, mode, on/off) to the overlay.</summary>
        public void ApplySettings()
        {
            _offHereStale = true; // the off lists may have changed
            ApplyColors();
            ApplyShortcut();
            ApplyHistoryKeys();
            Refresh();
        }

        public void Refresh()
        {
            if (!Settings.Enabled || (Settings.SearchOnly && !(_findOpen = FindDialogOpen())) ||
                (Settings.HideWhileEditing && Editing()))
            {
                StopFlash();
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
                    _pinHere = _pin.Book != null && _pin.SameSheet(PlaceOfSheet(window));
                    int sheetColor = SheetColorHere(window);
                    if (sheetColor != _sheetColor) { _sheetColor = sheetColor; ApplyColors(); }
                    _offHereStale = false;
                }
                bool ok = !_offHere && Geometry.TryCompute(window, _pinHere ? _pin.Row : 0, _pin.Column, out c);
#if DEBUG
                double tGeo = sw.Elapsed.TotalMilliseconds;
#endif
                if (ok)
                {
                    _watcher.Watch(c.Owner, c.Grid);
                    _owner = c.Owner;
                    _bands = c.Bands;
                    _pinBands = c.Pin;
                    _crosshair = c;
                    _labels = LabelRectangles(c);
                    _overlay.Show(c.Owner, Rectangles(c.Bands, c.Pin), _labels);
                }
                else
                {
                    StopFlash();
                    _overlay.Hide();
                }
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

        /// <summary>One rectangle per overlay window for the current style, mode, cell border, flash and pinned cell.</summary>
        private RECT[] Rectangles(Bands b, Bands pin)
        {
            bool row = Settings.Mode != HighlightMode.Column;
            bool column = Settings.Mode != HighlightMode.Row;
            var rects = new RECT[Overlay.Count];
            HighlightStyle style = Settings.Style;
            int width = Geometry.LineWidth;
            if (style == HighlightStyle.Dim)
            {
                Array.Copy(Layout.Dim(b.Area, row ? b.Row : default, column ? b.Column : default), 0, rects, FillWindows, 4);
            }
            else
            {
                if (style != HighlightStyle.Lines)
                {
                    if (row) { rects[FillWindows] = b.Left; rects[FillWindows + 1] = b.Right; }
                    if (column) { rects[FillWindows + 2] = b.Top; rects[FillWindows + 3] = b.Bottom; }
                }
                if (style != HighlightStyle.Fill)
                {
                    RECT[] lines = Layout.Lines(row ? b.Row : default, column ? b.Column : default, width);
                    Array.Copy(lines, 0, rects, LineWindows, 4);
                }
            }
            if (Settings.CellBorder)
                Array.Copy(Layout.Edges(b.Cell, width), 0, rects, BorderWindows, 4);
            if (_flashing)
                Array.Copy(Layout.Edges(Layout.Inflate(b.Cell, _flashGrow), Geometry.ScaleForScreen(3)), 0, rects, RingWindows, 4);
            if (Settings.Headings)
            {
                if (column) rects[HeadingWindows] = b.ColumnHeading;
                if (row) rects[HeadingWindows + 1] = b.RowHeading;
            }
            Array.Copy(Layout.Lines(row ? pin.Row : default, column ? pin.Column : default, width), 0, rects, PinLineWindows, 4);
            Array.Copy(Layout.Edges(pin.Cell, width), 0, rects, PinBorderWindows, 4);
            return rects;
        }

        /// <summary>
        /// The header labels' places (<see cref="Settings.HeaderLabels"/>): the row's in the row's
        /// color, the column's in the column's. Empty where Geometry found no text to show.
        /// </summary>
        private RECT[] LabelRectangles(Crosshair c)
        {
            var rects = new RECT[Overlay.LabelCount];
            if (!Settings.HeaderLabels) return rects;
            int margin = Geometry.ScaleForScreen(4);
            SIZE size = _overlay.SetLabel(0, c.RowLabel, RowColor);
            if (c.RowLabel != null) rects[0] = Layout.RowLabel(c.Bands, size.cx, size.cy, margin, c.RightToLeft);
            size = _overlay.SetLabel(1, c.ColumnLabel, ColumnColor);
            if (c.ColumnLabel != null) rects[1] = Layout.ColumnLabel(c.Bands, size.cx, size.cy, margin, c.RightToLeft);
            return rects;
        }

        // The last crosshair drawn, for the flash animation.
        private IntPtr _owner;
        private Bands _bands, _pinBands;
        private RECT[] _labels = new RECT[Overlay.LabelCount];
        private Crosshair _crosshair;

        // The flash: a ring around the active cell that shrinks onto it and fades out.
        private const int FlashMs = 450;
        private readonly System.Windows.Forms.Timer _flashTimer = new System.Windows.Forms.Timer { Interval = 15 };
        private bool _flashing;
        private int _flashStart, _flashGrow;
        // Where the active cell was, to tell a jump from a step to the next cell.
        private Place _last;

        /// <summary>
        /// The active cell moved, or another sheet or window became active. A move further than the
        /// next cell, or to another sheet, goes into the jump history. On the same sheet it also
        /// flashes after a jump by keyboard, Go To or Find; not for a mouse click, which shows where
        /// it went by itself.
        /// </summary>
        private void NoticeMove()
        {
            Place from = _last;
            RememberActiveCell();
            if (_navigating || from.Book == null || _last.Book == null) return;
            bool sameSheet = from.SameSheet(_last);
            if (sameSheet && Math.Abs(from.Row - _last.Row) <= 1 && Math.Abs(from.Column - _last.Column) <= 1) return;
            Record(from);
            if (sameSheet && Settings.Flash && (GetAsyncKeyState(VK_LBUTTON) & 0x8000) == 0) StartFlash();
        }

        /// <summary>Notes where the active cell is, so the next move can be told apart from a jump.</summary>
        private void RememberActiveCell()
        {
            _last = default;
            try
            {
                Excel.Range cell = _app.ActiveCell;
                if (cell == null || !(cell.Worksheet is Excel.Worksheet ws)) return;
                // Sheet objects from Excel are not the same .NET object each time; compare names.
                // Excel keeps the names of open workbooks apart, so a name finds its workbook.
                _last = new Place(((Excel.Workbook)ws.Parent).Name, ws.Name, cell.Row, cell.Column);
            }
            catch (COMException)
            {
                // Busy: the next move is not taken for a jump.
            }
        }

        /// <summary>The window's sheet as a place (row and column 0); empty for none.</summary>
        private static Place PlaceOfSheet(Excel.Window window) =>
            TryGetSheet(window, out Excel.Workbook book, out string sheet) ? new Place(book.Name, sheet, 0, 0) : default;

        /// <summary>A cell by workbook name, sheet name, row and column, held as text and numbers only.</summary>
        private struct Place
        {
            public readonly string Book, Sheet;
            public readonly int Row, Column;

            public Place(string book, string sheet, int row, int column)
            {
                Book = book;
                Sheet = sheet;
                Row = row;
                Column = column;
            }

            public bool SameSheet(Place other) => Book == other.Book && Sheet == other.Sheet;
            public bool SameCell(Place other) => SameSheet(other) && Row == other.Row && Column == other.Column;
            public Place InBook(string book) => new Place(book, Sheet, Row, Column);
        }

        // The jump history: where the active cell was before each jump, the latest last, and where
        // Back went from, for Forward. Kept for this Excel session only.
        private const int HistoryLength = 50;
        private readonly System.Collections.Generic.List<Place> _back = new System.Collections.Generic.List<Place>();
        private readonly System.Collections.Generic.List<Place> _forward = new System.Collections.Generic.List<Place>();
        // True while Back, Forward or Go to Pinned Cell moves the active cell: those moves are not jumps.
        private bool _navigating;

        public bool CanGoBack => _back.Count > 0;
        public bool CanGoForward => _forward.Count > 0;

        /// <summary>A jump left <paramref name="from"/>: it goes into the history, and Forward starts over.</summary>
        private void Record(Place from)
        {
            bool could = CanGoBack, couldForward = CanGoForward;
            Push(_back, from);
            _forward.Clear();
            if (could != CanGoBack || couldForward != CanGoForward) Ribbon.InvalidateNavigation();
        }

        private static void Push(System.Collections.Generic.List<Place> list, Place place)
        {
            if (list.Count > 0 && list[list.Count - 1].SameCell(place)) return;
            if (list.Count == HistoryLength) list.RemoveAt(0);
            list.Add(place);
        }

        /// <summary>Goes back to where the active cell was before the last jump.</summary>
        public void Back() => Navigate(_back, _forward);

        /// <summary>Goes forward again to where the active cell was before the last Back.</summary>
        public void Forward() => Navigate(_forward, _back);

        /// <summary>
        /// Moves to the latest place of <paramref name="from"/> and keeps the cell it left in
        /// <paramref name="to"/>. A place that no longer exists (its workbook closed, its sheet
        /// renamed or deleted) is dropped, and the one before it is tried.
        /// </summary>
        private void Navigate(System.Collections.Generic.List<Place> from, System.Collections.Generic.List<Place> to)
        {
            bool could = CanGoBack, couldForward = CanGoForward;
            RememberActiveCell();
            Place here = _last;
            while (from.Count > 0)
            {
                Place target = from[from.Count - 1];
                from.RemoveAt(from.Count - 1);
                if (target.SameCell(here) || !GoTo(target)) continue;
                if (here.Book != null) Push(to, here);
                break;
            }
            if (could != CanGoBack || couldForward != CanGoForward) Ribbon.InvalidateNavigation();
        }

        /// <summary>
        /// Selects the cell of <paramref name="place"/>, activating its workbook and sheet and
        /// scrolling it into view, then flashes it. False if it is not there any more.
        /// </summary>
        private bool GoTo(Place place)
        {
            try
            {
                Excel.Workbook book = _app.Workbooks[place.Book];
                if (!(book.Worksheets[place.Sheet] is Excel.Worksheet sheet)) return false;
                Excel.Range cell = (Excel.Range)sheet.Cells[place.Row, place.Column];
                _navigating = true;
                try { _app.Goto(cell, false); }
                finally { _navigating = false; }
            }
            catch (COMException)
            {
                return false;
            }
            RememberActiveCell();
            Refresh();
            StartFlash();
            return true;
        }

        // The pinned cell, shown on its sheet with lines along its row and column; empty for none.
        // Kept for this Excel session only.
        private Place _pin;
        private bool _pinHere;

        public bool Pinned => _pin.Book != null;

        /// <summary>Pins the active cell, or takes the pin away if there is one.</summary>
        public void TogglePin()
        {
            if (Pinned) _pin = default;
            else
            {
                RememberActiveCell();
                _pin = _last;
            }
            _offHereStale = true;
            Refresh();
            Ribbon.InvalidateNavigation();
        }

        /// <summary>Goes to the pinned cell; the cell it leaves goes into the jump history.</summary>
        public void GoToPin()
        {
            if (!Pinned) return;
            RememberActiveCell();
            Place here = _last;
            if (GoTo(_pin) && here.Book != null && !here.SameCell(_pin)) Record(here);
        }

        /// <summary>A workbook was saved under another name: its places in the history and the pin follow it.</summary>
        private void RenameBook(string from, string to)
        {
            void Rename(System.Collections.Generic.List<Place> list)
            {
                for (int i = 0; i < list.Count; i++) if (list[i].Book == from) list[i] = list[i].InBook(to);
            }
            Rename(_back);
            Rename(_forward);
            if (_pin.Book == from) _pin = _pin.InBook(to);
            if (_last.Book == from) _last = _last.InBook(to);
        }

        private const int VK_LBUTTON = 0x01;

        private void StartFlash()
        {
            _flashing = true;
            _flashStart = Environment.TickCount;
            _flashGrow = Geometry.ScaleForScreen(24);
            for (int i = 0; i < 4; i++) _overlay.SetFade(RingWindows + i, 255);
            _flashTimer.Start();
        }

        private void FlashStep()
        {
            double t = (Environment.TickCount - _flashStart) / (double)FlashMs;
            if (t >= 1 || _owner == IntPtr.Zero) { StopFlash(); RedrawLast(); return; }
            double left = 1 - t;
            _flashGrow = (int)Math.Round(Geometry.ScaleForScreen(24) * left * left);
            byte fade = (byte)Math.Round(255 * left);
            for (int i = 0; i < 4; i++) _overlay.SetFade(RingWindows + i, fade);
            RedrawLast();
        }

        private void StopFlash()
        {
            if (!_flashing) return;
            _flashing = false;
            _flashTimer.Stop();
        }

        /// <summary>Draws the last crosshair again, as the flash moves on; no call to Excel.</summary>
        private void RedrawLast()
        {
            if (_owner != IntPtr.Zero && Settings.Enabled) _overlay.Show(_owner, Rectangles(_bands, _pinBands), _labels);
        }

        // Excel edits a cell in place in a child window of class EXCEL6, shown over the cell only
        // while editing. Found once per Excel window.
        private IntPtr _editorOwner, _editor;

        /// <summary>True while a cell is being edited in place in the active Excel window.</summary>
        private bool Editing()
        {
            IntPtr owner = (IntPtr)_app.Hwnd;
            if (owner != _editorOwner || !IsWindow(_editor))
            {
                _editorOwner = owner;
                _editor = IntPtr.Zero;
                var name = new System.Text.StringBuilder(16);
                EnumChildWindows(owner, (h, _) =>
                {
                    name.Length = 0;
                    GetClassName(h, name, name.Capacity);
                    if (name.ToString() != "EXCEL6") return true;
                    _editor = h;
                    return false;
                }, IntPtr.Zero);
            }
            return _editor != IntPtr.Zero && IsWindowVisible(_editor) && GetWindowRect(_editor, out RECT r) && !r.IsEmpty;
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

        /// <summary>The window's sheet's own color, or None.</summary>
        private static int SheetColorHere(Excel.Window window) =>
            TryGetSheet(window, out Excel.Workbook book, out string sheet) ? SheetColors.Current.Get(book.FullName, sheet) : SheetColors.None;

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

        private void OnSelectionChange(object sheet, Excel.Range target)
        {
            NoticeMove();
            Refresh();
        }

        private void OnSheetChange(object sheet, Excel.Range target) => Geometry.DataChanged();
        private void OnSheetEvent(object sheet) { ActiveSheetChanged(); NoticeMove(); Refresh(); }
        private void OnWindowActivate(Excel.Workbook book, Excel.Window window) { ActiveSheetChanged(); NoticeMove(); Refresh(); }
        private void OnWindowEvent(Excel.Workbook book, Excel.Window window) => Refresh();
        private void OnWorkbookEvent(Excel.Workbook book) { ActiveSheetChanged(); _watcher.Signal(); }

        private void ActiveSheetChanged()
        {
            _offHereStale = true;
            Ribbon.InvalidateExclusions();
        }

        // Save As gives the workbook a new full name; its off list goes with it.
        private string _savingFrom, _savingName;
        private bool _savingFromSaved;

        private void OnBeforeSave(Excel.Workbook book, bool saveAsUI, ref bool cancel)
        {
            _savingFrom = book.FullName;
            _savingName = book.Name;
            _savingFromSaved = book.Path.Length > 0;
        }

        private void OnAfterSave(Excel.Workbook book, bool success)
        {
            if (success && _savingFrom != null)
            {
                Exclusions.Current.CopyOnSaveAs(_savingFrom, _savingFromSaved, book.FullName);
                SheetColors.Current.CopyOnSaveAs(_savingFrom, _savingFromSaved, book.FullName);
                if (book.Name != _savingName) RenameBook(_savingName, book.Name);
            }
            _savingFrom = null;
            ActiveSheetChanged();
        }

        public void Dispose()
        {
            if (_assigned != ShortcutKey.None)
            {
                try { ReleaseKeys(); } catch (COMException) { }
            }
            if (_historyKeys)
            {
                try { _app.OnKey(BackKey); _app.OnKey(ForwardKey); } catch (COMException) { }
            }
            _flashTimer.Dispose();
            _app.SheetChange -= OnSheetChange;
            _app.SheetSelectionChange -= OnSelectionChange;
            _app.SheetActivate -= OnSheetEvent;
            _app.WindowActivate -= OnWindowActivate;
            _app.WindowResize -= OnWindowEvent;
            _app.WorkbookOpen -= OnWorkbookEvent;
            ((Excel.AppEvents_Event)_app).NewWorkbook -= OnWorkbookEvent;
            _app.WorkbookActivate -= OnWorkbookEvent;
            _watcher.Dispose();
            _overlay.Dispose();
        }
    }
}

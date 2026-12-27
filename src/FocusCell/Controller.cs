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
            _overlay.SetColor(Settings.Color, Settings.EffectiveColumnColor, Settings.Alpha);
            _app.SheetSelectionChange += OnSelectionChange;
            _app.SheetActivate += OnSheetEvent;
            _app.WindowActivate += OnWindowEvent;
            _app.WindowResize += OnWindowEvent;
            // At startup the add-in loads before any workbook window exists; draw once one appears.
            _app.WorkbookOpen += OnWorkbookEvent;
            ((Excel.AppEvents_Event)_app).NewWorkbook += OnWorkbookEvent;
            _app.WorkbookActivate += OnWorkbookEvent;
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

        /// <summary>Applies changed settings (color, opacity, mode, on/off) to the overlay.</summary>
        public void ApplySettings()
        {
            _overlay.SetColor(Settings.Color, Settings.EffectiveColumnColor, Settings.Alpha);
            ApplyShortcut();
            Refresh();
        }

        public void Refresh()
        {
            if (!Settings.Enabled)
            {
                _overlay.Hide();
                return;
            }
#if DEBUG
            var sw = System.Diagnostics.Stopwatch.StartNew();
#endif
            try
            {
                bool ok = Geometry.TryCompute(_app.ActiveWindow, out Crosshair c);
#if DEBUG
                double tGeo = sw.Elapsed.TotalMilliseconds;
#endif
                if (ok)
                {
                    _watcher.Watch(c.Owner, c.Grid);
                    bool row = Settings.Mode != HighlightMode.Column;
                    bool column = Settings.Mode != HighlightMode.Row;
                    _overlay.Show(c.Owner,
                        row ? c.Left : default, row ? c.Right : default,
                        column ? c.Top : default, column ? c.Bottom : default);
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

        private static readonly int _processId = System.Diagnostics.Process.GetCurrentProcess().Id;

        private void OnSelectionChange(object sheet, Excel.Range target) => Refresh();
        private void OnSheetEvent(object sheet) => Refresh();
        private void OnWindowEvent(Excel.Workbook book, Excel.Window window) => Refresh();
        private void OnWorkbookEvent(Excel.Workbook book) => _watcher.Signal();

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

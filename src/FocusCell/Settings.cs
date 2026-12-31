using System;
using System.Globalization;
using Microsoft.Win32;

namespace FocusCell
{
    internal enum HighlightMode { Both = 0, Row = 1, Column = 2 }

    /// <summary>
    /// Filled bands, lines along the edges of the row and the column, both together, or the rest
    /// of the sheet dimmed with the row and the column left clear.
    /// </summary>
    internal enum HighlightStyle { Fill = 0, Lines = 1, FillAndLines = 2, Dim = 3 }

    /// <summary>How thick the lines and the cell border are.</summary>
    internal enum LineThickness { Thin = 0, Medium = 1, Thick = 2 }

    /// <summary>
    /// The keyboard shortcut that turns the highlight on and off. Only Ctrl+Shift keys Excel leaves
    /// free: Ctrl+Alt is AltGr on many keyboards, where it types characters such as @.
    /// </summary>
    internal enum ShortcutKey { None = 0, CtrlShiftQ = 1, CtrlShiftH = 2, CtrlShiftY = 3 }

    /// <summary>User preferences, stored per user in HKCU so nothing is written into workbooks.</summary>
    internal static class Settings
    {
        private const string KeyPath = @"Software\FocusCell";

        // Matches Excel 365's own Focus Cell highlight, measured on screen over white and black
        // cells: #00B24D at 56/255 opacity renders as #C7EED8 on white.
        public const int DefaultColor = 0x00B24D;
        public const byte DefaultAlpha = 56;

        public static bool Enabled { get; private set; } = true;
        public static int Color { get; private set; } = DefaultColor;
        /// <summary>The column band's color, or <see cref="SameAsRow"/> to use <see cref="Color"/> for both.</summary>
        public static int ColumnColor { get; private set; } = SameAsRow;
        public const int SameAsRow = -1;
        /// <summary>The color the column band is drawn in.</summary>
        public static int EffectiveColumnColor => ColumnColor == SameAsRow ? Color : ColumnColor;
        public static byte Alpha { get; private set; } = DefaultAlpha;
        public static HighlightMode Mode { get; private set; } = HighlightMode.Both;
        public static HighlightStyle Style { get; private set; } = HighlightStyle.Fill;
        /// <summary>A line around the active cell, in the highlight colors.</summary>
        public static bool CellBorder { get; private set; }
        /// <summary>The bands span every selected row and column, not only the active cell's.</summary>
        public static bool WholeSelection { get; private set; }
        /// <summary>Show the highlight only while Excel's Find and Replace dialog is open.</summary>
        public static bool SearchOnly { get; private set; }
        /// <summary>Also tint the active cell's column letter and row number in the headings.</summary>
        public static bool Headings { get; private set; }
        /// <summary>How thick the lines of the Lines style and the cell border are.</summary>
        public static LineThickness Thickness { get; private set; } = LineThickness.Thin;
        /// <summary>A short ring around the active cell after it jumps further than the next cell.</summary>
        public static bool Flash { get; private set; }
        /// <summary>Hide the highlight while a cell is being edited in place.</summary>
        public static bool HideWhileEditing { get; private set; }
        /// <summary>Keep the bands within the table or block of data around the active cell.</summary>
        public static bool DataOnly { get; private set; }
        /// <summary>Name the active cell's row and column in small labels while their headers are off screen.</summary>
        public static bool HeaderLabels { get; private set; }
        /// <summary>
        /// The key that toggles the highlight. None by default so no Excel key is taken unasked.
        /// Stored in the value "Shortcut", where 1 was Ctrl+Shift+Q before the choice existed.
        /// </summary>
        public static ShortcutKey Shortcut { get; private set; }
        /// <summary>Alt+Left and Alt+Right go back and forward in the jump history. Off by default: they take Excel's keys for rotating a shape.</summary>
        public static bool HistoryKeys { get; private set; }
        /// <summary>Install signed updates from GitHub Releases once a day. On by default.</summary>
        public static bool AutoUpdate { get; private set; } = true;
        public static DateTime LastUpdateCheck { get; private set; } = DateTime.MinValue;

        public static void Load()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (key == null) return;
                Enabled = Read(key, nameof(Enabled), 1) != 0;
                Color = Read(key, nameof(Color), DefaultColor) & 0xFFFFFF;
                int column = Read(key, nameof(ColumnColor), SameAsRow);
                ColumnColor = column >= 0 && column <= 0xFFFFFF ? column : SameAsRow;
                Alpha = (byte)(Read(key, nameof(Alpha), DefaultAlpha) & 0xFF);
                int mode = Read(key, nameof(Mode), 0);
                Mode = mode >= 0 && mode <= 2 ? (HighlightMode)mode : HighlightMode.Both;
                int style = Read(key, nameof(Style), 0);
                Style = style >= 0 && style <= 3 ? (HighlightStyle)style : HighlightStyle.Fill;
                int thickness = Read(key, nameof(Thickness), 0);
                Thickness = thickness >= 0 && thickness <= 2 ? (LineThickness)thickness : LineThickness.Thin;
                Flash = Read(key, nameof(Flash), 0) != 0;
                HideWhileEditing = Read(key, nameof(HideWhileEditing), 0) != 0;
                DataOnly = Read(key, nameof(DataOnly), 0) != 0;
                HeaderLabels = Read(key, nameof(HeaderLabels), 0) != 0;
                CellBorder = Read(key, nameof(CellBorder), 0) != 0;
                WholeSelection = Read(key, nameof(WholeSelection), 0) != 0;
                SearchOnly = Read(key, nameof(SearchOnly), 0) != 0;
                Headings = Read(key, nameof(Headings), 0) != 0;
                int shortcut = Read(key, nameof(Shortcut), 0);
                Shortcut = shortcut >= 0 && shortcut <= 3 ? (ShortcutKey)shortcut : ShortcutKey.None;
                HistoryKeys = Read(key, nameof(HistoryKeys), 0) != 0;
                AutoUpdate = Read(key, nameof(AutoUpdate), 1) != 0;
                if (key.GetValue(nameof(LastUpdateCheck)) is string last &&
                    DateTime.TryParse(last, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var time))
                    LastUpdateCheck = time;
            }
        }

        public static void SetEnabled(bool value) { Enabled = value; Write(nameof(Enabled), value ? 1 : 0); }
        public static void SetColor(int rgb) { Color = rgb & 0xFFFFFF; Write(nameof(Color), Color); }
        public static void SetColumnColor(int rgb) { ColumnColor = rgb == SameAsRow ? SameAsRow : rgb & 0xFFFFFF; Write(nameof(ColumnColor), ColumnColor); }
        public static void SetAlpha(byte value) { Alpha = value; Write(nameof(Alpha), value); }
        public static void SetMode(HighlightMode value) { Mode = value; Write(nameof(Mode), (int)value); }
        public static void SetStyle(HighlightStyle value) { Style = value; Write(nameof(Style), (int)value); }
        public static void SetCellBorder(bool value) { CellBorder = value; Write(nameof(CellBorder), value ? 1 : 0); }
        public static void SetWholeSelection(bool value) { WholeSelection = value; Write(nameof(WholeSelection), value ? 1 : 0); }
        public static void SetSearchOnly(bool value) { SearchOnly = value; Write(nameof(SearchOnly), value ? 1 : 0); }
        public static void SetHeadings(bool value) { Headings = value; Write(nameof(Headings), value ? 1 : 0); }
        public static void SetShortcut(ShortcutKey value) { Shortcut = value; Write(nameof(Shortcut), (int)value); }
        public static void SetThickness(LineThickness value) { Thickness = value; Write(nameof(Thickness), (int)value); }
        public static void SetFlash(bool value) { Flash = value; Write(nameof(Flash), value ? 1 : 0); }
        public static void SetHideWhileEditing(bool value) { HideWhileEditing = value; Write(nameof(HideWhileEditing), value ? 1 : 0); }
        public static void SetDataOnly(bool value) { DataOnly = value; Write(nameof(DataOnly), value ? 1 : 0); }
        public static void SetHeaderLabels(bool value) { HeaderLabels = value; Write(nameof(HeaderLabels), value ? 1 : 0); }
        public static void SetHistoryKeys(bool value) { HistoryKeys = value; Write(nameof(HistoryKeys), value ? 1 : 0); }

        public const byte HighVisibilityAlpha = 110;

        /// <summary>The strongest look, for low vision: the most visible opacity, a thick cell border, the headings.</summary>
        public static void HighVisibility()
        {
            SetAlpha(HighVisibilityAlpha);
            SetThickness(LineThickness.Thick);
            SetCellBorder(true);
            SetHeadings(true);
        }
        public static void SetAutoUpdate(bool value) { AutoUpdate = value; Write(nameof(AutoUpdate), value ? 1 : 0); }

        public static void SetLastUpdateCheck(DateTime utc)
        {
            LastUpdateCheck = utc;
            using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
                key.SetValue(nameof(LastUpdateCheck), utc.ToString("o", CultureInfo.InvariantCulture), RegistryValueKind.String);
        }

        /// <summary>Back to the defaults; the on/off state is kept.</summary>
        public static void ResetLook()
        {
            SetColor(DefaultColor);
            SetColumnColor(SameAsRow);
            SetAlpha(DefaultAlpha);
            SetMode(HighlightMode.Both);
            SetStyle(HighlightStyle.Fill);
            SetCellBorder(false);
            SetWholeSelection(false);
            SetSearchOnly(false);
            SetHeadings(false);
            SetThickness(LineThickness.Thin);
            SetFlash(false);
            SetHideWhileEditing(false);
            SetDataOnly(false);
            SetHeaderLabels(false);
        }

        private static int Read(RegistryKey key, string name, int fallback) =>
            key.GetValue(name) is int value ? value : fallback;

        private static void Write(string name, int value)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
                key.SetValue(name, value, RegistryValueKind.DWord);
        }
    }
}

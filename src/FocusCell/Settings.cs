using System;
using System.Globalization;
using Microsoft.Win32;

namespace FocusCell
{
    internal enum HighlightMode { Both = 0, Row = 1, Column = 2 }

    /// <summary>Filled bands, or lines along the edges of the row and the column.</summary>
    internal enum HighlightStyle { Fill = 0, Lines = 1 }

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
        /// <summary>Ctrl+Shift+Q toggles the highlight. Off by default so no Excel key is taken unasked.</summary>
        public static bool Shortcut { get; private set; }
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
                Style = Read(key, nameof(Style), 0) == 1 ? HighlightStyle.Lines : HighlightStyle.Fill;
                CellBorder = Read(key, nameof(CellBorder), 0) != 0;
                WholeSelection = Read(key, nameof(WholeSelection), 0) != 0;
                SearchOnly = Read(key, nameof(SearchOnly), 0) != 0;
                Headings = Read(key, nameof(Headings), 0) != 0;
                Shortcut = Read(key, nameof(Shortcut), 0) != 0;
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
        public static void SetShortcut(bool value) { Shortcut = value; Write(nameof(Shortcut), value ? 1 : 0); }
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

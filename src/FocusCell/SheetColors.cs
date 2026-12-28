using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Win32;

namespace FocusCell
{
    /// <summary>
    /// Highlight colors chosen for single sheets. Stored like <see cref="Exclusions"/>, per user in
    /// HKCU\Software\FocusCell\SheetColors and never in the workbook: one multi-string value per
    /// saved workbook, named by its full path, with one "sheet name, tab, RRGGBB" line per sheet.
    /// An unsaved workbook's colors live in memory until it is saved.
    /// </summary>
    internal sealed class SheetColors
    {
        public const int None = -1;
        private const string KeyPath = @"Software\FocusCell\SheetColors";

        public static SheetColors Current { get; private set; } = new SheetColors(null);

        private readonly Dictionary<string, Dictionary<string, int>> _books =
            new Dictionary<string, Dictionary<string, int>>(StringComparer.OrdinalIgnoreCase);
        private readonly Action<string, string[]> _save;

        /// <param name="save">Writes one workbook's lines (empty: remove it); null keeps everything in memory.</param>
        public SheetColors(Action<string, string[]> save) => _save = save;

        public static void Load()
        {
            var colors = new SheetColors(Persist);
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (key != null)
                    foreach (string book in key.GetValueNames())
                        if (key.GetValue(book) is string[] lines)
                        {
                            var sheets = Parse(lines);
                            if (sheets.Count > 0) colors._books[book] = sheets;
                        }
            }
            Current = colors;
        }

        /// <summary>The sheet's own color, or <see cref="None"/>.</summary>
        public int Get(string book, string sheet) =>
            _books.TryGetValue(book, out var sheets) && sheets.TryGetValue(sheet, out int rgb) ? rgb : None;

        /// <param name="rgb">The color, or <see cref="None"/> to remove the sheet's own color.</param>
        /// <param name="saved">False for a workbook with no file yet: kept in memory only.</param>
        public void Set(string book, bool saved, string sheet, int rgb)
        {
            if (!_books.TryGetValue(book, out var sheets))
            {
                if (rgb == None) return;
                _books[book] = sheets = NewMap();
            }
            if (rgb == None) sheets.Remove(sheet);
            else sheets[sheet] = rgb & 0xFFFFFF;
            if (sheets.Count == 0) _books.Remove(book);
            if (saved) _save?.Invoke(book, Format(sheets));
        }

        /// <summary>After Save As the new file starts with the old one's colors, as in <see cref="Exclusions.CopyOnSaveAs"/>.</summary>
        public void CopyOnSaveAs(string from, bool fromSaved, string to)
        {
            if (string.Equals(from, to, StringComparison.OrdinalIgnoreCase) || !_books.TryGetValue(from, out var sheets)) return;
            _books[to] = new Dictionary<string, int>(sheets, StringComparer.OrdinalIgnoreCase);
            if (!fromSaved) _books.Remove(from);
            _save?.Invoke(to, Format(sheets));
        }

        internal static Dictionary<string, int> Parse(string[] lines)
        {
            var sheets = NewMap();
            foreach (string line in lines)
            {
                int tab = line.LastIndexOf('\t');
                if (tab > 0 && int.TryParse(line.Substring(tab + 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int rgb))
                    sheets[line.Substring(0, tab)] = rgb & 0xFFFFFF;
            }
            return sheets;
        }

        internal static string[] Format(Dictionary<string, int> sheets) =>
            sheets.Select(p => p.Key + "\t" + p.Value.ToString("X6", CultureInfo.InvariantCulture)).ToArray();

        private static Dictionary<string, int> NewMap() =>
            new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase); // Excel sheet names ignore case

        private static void Persist(string book, string[] lines)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
            {
                if (lines.Length == 0) key.DeleteValue(book, false);
                else key.SetValue(book, lines, RegistryValueKind.MultiString);
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Win32;

namespace FocusCell
{
    /// <summary>
    /// Sheets and workbooks the user turned the highlight off for. Stored per user in
    /// HKCU\Software\FocusCell\Off, never in the workbook: one multi-string value per saved workbook,
    /// named by its full path, listing the sheet names; "*" stands for the whole workbook (Excel does
    /// not allow * in a sheet name). An unsaved workbook has no path yet, so its entry lives only in
    /// memory until it is saved. Renaming a sheet or moving the file outside Excel loses the entry.
    /// </summary>
    internal sealed class Exclusions
    {
        public const string WholeWorkbook = "*";
        private const string KeyPath = @"Software\FocusCell\Off";

        public static Exclusions Current { get; private set; } = new Exclusions(null);

        private readonly Dictionary<string, HashSet<string>> _books =
            new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        private readonly Action<string, string[]> _save;

        /// <param name="save">Writes one workbook's list (empty: remove it); null keeps everything in memory.</param>
        public Exclusions(Action<string, string[]> save) => _save = save;

        /// <summary>Reads the stored lists from the registry and writes changes back there.</summary>
        public static void Load()
        {
            var list = new Exclusions(Persist);
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (key != null)
                    foreach (string book in key.GetValueNames())
                        if (key.GetValue(book) is string[] sheets && sheets.Length > 0)
                            list._books[book] = NewSet(sheets);
            }
            Current = list;
        }

        /// <summary>True if the highlight is off on this sheet, or in its whole workbook.</summary>
        public bool IsOff(string book, string sheet) =>
            _books.TryGetValue(book, out var sheets) && (sheets.Contains(WholeWorkbook) || sheets.Contains(sheet));

        public bool IsSheetOff(string book, string sheet) => _books.TryGetValue(book, out var s) && s.Contains(sheet);

        public bool IsWorkbookOff(string book) => IsSheetOff(book, WholeWorkbook);

        /// <param name="saved">False for a workbook with no file yet: kept in memory only.</param>
        public void SetSheetOff(string book, bool saved, string sheet, bool off)
        {
            if (!_books.TryGetValue(book, out var sheets))
            {
                if (!off) return;
                _books[book] = sheets = NewSet(Array.Empty<string>());
            }
            if (off) sheets.Add(sheet);
            else sheets.Remove(sheet);
            if (sheets.Count == 0) _books.Remove(book);
            if (saved) _save?.Invoke(book, sheets.ToArray());
        }

        public void SetWorkbookOff(string book, bool saved, bool off) => SetSheetOff(book, saved, WholeWorkbook, off);

        /// <summary>
        /// After Save As: the new file starts with the old one's list. A file that was saved before
        /// keeps its own list; an unsaved workbook's in-memory list moves to the file.
        /// </summary>
        public void CopyOnSaveAs(string from, bool fromSaved, string to)
        {
            if (string.Equals(from, to, StringComparison.OrdinalIgnoreCase) || !_books.TryGetValue(from, out var sheets)) return;
            _books[to] = NewSet(sheets);
            if (!fromSaved) _books.Remove(from);
            _save?.Invoke(to, sheets.ToArray());
        }

        private static HashSet<string> NewSet(IEnumerable<string> items) =>
            new HashSet<string>(items, StringComparer.OrdinalIgnoreCase); // Excel sheet names ignore case

        private static void Persist(string book, string[] sheets)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
            {
                if (sheets.Length == 0) key.DeleteValue(book, false);
                else key.SetValue(book, sheets, RegistryValueKind.MultiString);
            }
        }
    }
}

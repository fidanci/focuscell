using ExcelDna.Integration;

namespace FocusCell
{
    /// <summary>UI text in Turkish or English, chosen from Excel's UI language.</summary>
    internal static class Strings
    {
        private const int MsoLanguageIdUI = 2;
        private const int Turkish = 1055;

        private static bool? _turkish;

        private static bool IsTurkish
        {
            get
            {
                if (_turkish == null)
                {
                    try
                    {
                        dynamic app = ExcelDnaUtil.Application;
                        _turkish = (int)app.LanguageSettings.LanguageID[MsoLanguageIdUI] == Turkish;
                    }
                    catch
                    {
                        _turkish = false;
                    }
                }
                return _turkish.Value;
            }
        }

        public static string GroupHighlight => IsTurkish ? "Vurgu" : "Highlight";
        public static string ToggleLabel => IsTurkish ? "Vurgula" : "Highlight";
        public static string ToggleTip => IsTurkish
            ? "Aktif hücrenin satırını ve sütununu vurgular."
            : "Highlights the row and column of the active cell.";
    }
}

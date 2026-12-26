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

        private static string T(string tr, string en) => IsTurkish ? tr : en;

        public static string GroupHighlight => T("Vurgu", "Highlight");
        public static string ToggleLabel => T("Vurgula", "Highlight");
        public static string ToggleTip => T("Aktif hücrenin satırını ve sütununu vurgular.",
                                            "Highlights the row and column of the active cell.");
        public static string ColorLabel => T("Renk", "Color");
        public static string ColorTip => T("Vurgu rengini seçin.", "Choose the highlight color.");
        public static string MoreColors => T("Diğer Renkler...", "More Colors...");
        public static string OpacityLabel => T("Opaklık", "Opacity");
        public static string ModeLabel => T("Göster", "Show");
        public static string ShortcutLabel => T("Kısayol (Ctrl+Shift+Q)", "Shortcut (Ctrl+Shift+Q)");
        public static string ShortcutTip => T("Açıkken Ctrl+Shift+Q vurguyu açıp kapatır. Bu tuşları kullanan başka bir komut varsa kapalı bırakın.",
                                              "When on, Ctrl+Shift+Q turns the highlight on or off. Leave it off if another command uses these keys.");
        public static string ResetLabel => T("Varsayılana Dön", "Reset");
        public static string ResetTip => T("Rengi, opaklığı ve gösterimi varsayılana döndürür.",
                                           "Restores the default color, opacity and display.");

        public static string Mode(HighlightMode mode)
        {
            switch (mode)
            {
                case HighlightMode.Row: return T("Yalnızca satır", "Row only");
                case HighlightMode.Column: return T("Yalnızca sütun", "Column only");
                default: return T("Satır ve sütun", "Row and column");
            }
        }

        public static string Opacity(int index)
        {
            switch (index)
            {
                case 0: return T("Hafif", "Light");
                case 1: return T("Normal (Excel)", "Normal (Excel)");
                case 2: return T("Belirgin", "Strong");
                default: return T("Çok belirgin", "Very strong");
            }
        }

        public static string Color(int index)
        {
            string[] tr = { "Yeşil (Excel)", "Mavi", "Turkuaz", "Mor", "Pembe", "Kırmızı", "Turuncu", "Sarı" };
            string[] en = { "Green (Excel)", "Blue", "Teal", "Purple", "Pink", "Red", "Orange", "Yellow" };
            return IsTurkish ? tr[index] : en[index];
        }
    }
}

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
#if DEBUG
                    // Dev builds only: force a language for screenshots ("tr" or "en").
                    using (var dev = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\FocusCell\Dev"))
                        if (dev?.GetValue("Language") is string language) _turkish = language == "tr";
                    if (_turkish != null) return _turkish.Value;
#endif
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
        public static string ToggleTip => T("Seçili hücrenin bulunduğu satırı ve sütunu vurgular. Tıklayarak açıp kapatabilirsiniz.",
                                            "Highlights the row and column of the active cell.");
        public static string ColorLabel => T("Renk", "Color");
        public static string ColorTip => T("Vurgu rengini seçin.", "Choose the highlight color.");
        public static string MoreColors => T("Diğer Renkler...", "More Colors...");
        public static string OpacityLabel => T("Opaklık", "Opacity");
        public static string ModeLabel => T("Göster", "Show");
        public static string ShortcutLabel => T("Kısayol (Ctrl+Shift+Q)", "Shortcut (Ctrl+Shift+Q)");
        public static string ShortcutTip => T("İşaretlerseniz Ctrl+Shift+Q tuşlarıyla vurguyu açıp kapatabilirsiniz. Bu tuşları başka bir iş için kullanıyorsanız işaretlemeyin.",
                                              "When on, Ctrl+Shift+Q turns the highlight on or off. Leave it off if another command uses these keys.");
        public static string AutoUpdateLabel => T("Otomatik güncelle", "Update automatically");
        public static string AutoUpdateTip => T("İşaretliyse FocusCell günde bir kez GitHub'da yeni sürüm olup olmadığına bakar. İmzası doğrulanan yeni sürümü indirip kurar. Yeni sürüm, Excel'i bir sonraki açışınızda devreye girer.",
            "When on, checks GitHub for a new version once a day. A version whose signature checks out is downloaded and takes effect the next time Excel starts.");
        public static string UpdatePending(string version) => T("v" + version + " kuruldu. Excel'i yeniden açtığınızda devreye girecek.",
            "v" + version + " is installed and takes effect the next time Excel starts.");
        public static string VersionLine(string version) => T("Kurulu sürüm: v", "Installed version: v") + version;
        public static string ResetLabel => T("Varsayılana Dön", "Reset");
        public static string ResetTip => T("Rengi, opaklığı ve gösterimi ilk ayarlarına döndürür.",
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

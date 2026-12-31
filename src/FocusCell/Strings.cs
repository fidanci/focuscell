using ExcelDna.Integration;

namespace FocusCell
{
    /// <summary>
    /// UI text in Excel's own UI language. The text lives in i18n/*.json and is compiled
    /// into Strings.g.cs by tools/build_i18n.py; a language Excel uses that is not there
    /// falls back to English.
    /// </summary>
    internal static partial class Strings
    {
        private const int MsoLanguageIdUI = 2;
        private const string English = "en-us";

        private static string[] _texts;

        /// <summary>The catalog code in use, such as "de-de".</summary>
        public static string Language { get; private set; } = English;

        private static string[] Texts
        {
            get
            {
                if (_texts == null)
                {
                    Language = Detect();
                    _texts = Table[Language];
                }
                return _texts;
            }
        }

        private static string Detect()
        {
#if DEBUG
            // Dev builds only: force a language for screenshots, as a catalog code ("de-de") or "tr"/"en".
            using (var dev = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\FocusCell\Dev"))
                if (dev?.GetValue("Language") is string forced)
                {
                    forced = forced.ToLowerInvariant();
                    if (forced == "tr") forced = "tr-tr";
                    if (forced == "en") forced = English;
                    if (Table.ContainsKey(forced)) return forced;
                }
#endif
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                return FromLcid((int)app.LanguageSettings.LanguageID[MsoLanguageIdUI]);
            }
            catch
            {
                return English;
            }
        }

        /// <summary>Exact language first, then the same language in another region, then English.</summary>
        internal static string FromLcid(int lcid)
        {
            if (Lcids.TryGetValue(lcid, out string code) && Table.ContainsKey(code)) return code;
            if (PrimaryLanguages.TryGetValue(lcid & 0x3FF, out code) && Table.ContainsKey(code)) return code;
            return English;
        }

        private static string T(int key) => Texts[key] ?? Table[English][key];

        public static string GroupHighlight => T(KGroupHighlight);
        public static string ToggleLabel => T(KToggleLabel);
        public static string ToggleTip => T(KToggleTip);
        public static string ColorLabel => T(KColorLabel);
        public static string ColorTip => T(KColorTip);
        public static string MoreColors => T(KMoreColors);
        public static string ColumnColorLabel => T(KColumnColorLabel);
        public static string ColumnColorTip => T(KColumnColorTip);
        public static string SameAsRow => T(KSameAsRow);
        public static string OpacityLabel => T(KOpacityLabel);
        public static string ModeLabel => T(KModeLabel);
        public static string ShortcutLabel => T(KShortcutLabel);
        public static string ShortcutTip => T(KShortcutTip);
        public static string AutoUpdateLabel => T(KAutoUpdateLabel);
        public static string AutoUpdateTip => T(KAutoUpdateTip);
        public static string UpdatePending(string version) => T(KUpdatePending).Replace("{0}", version);
        public static string VersionLine(string version) => T(KVersionLine).Replace("{0}", version);
        public static string CheckUpdatesLabel => T(KCheckUpdatesLabel);
        public static string CheckUpdatesTip => T(KCheckUpdatesTip);
        public static string UpToDate(string version) => T(KUpToDate).Replace("{0}", version);
        public static string UpdateFailed => T(KUpdateFailed);
        public static string ResetLabel => T(KResetLabel);
        public static string ResetTip => T(KResetTip);

        public static string Mode(HighlightMode mode)
        {
            switch (mode)
            {
                case HighlightMode.Row: return T(KModeRow);
                case HighlightMode.Column: return T(KModeColumn);
                default: return T(KModeBoth);
            }
        }

        public static string SheetOffLabel => T(KSheetOffLabel);
        public static string SheetOffTip => T(KSheetOffTip);
        public static string BookOffLabel => T(KBookOffLabel);
        public static string BookOffTip => T(KBookOffTip);
        public static string StyleLabel => T(KStyleLabel);
        public static string Style(HighlightStyle style)
        {
            switch (style)
            {
                case HighlightStyle.Lines: return T(KStyleLines);
                case HighlightStyle.FillAndLines: return T(KStyleFillLines);
                case HighlightStyle.Dim: return T(KStyleDim);
                default: return T(KStyleFill);
            }
        }

        public static string ThicknessLabel => T(KThicknessLabel);
        public static string Thickness(int index) => T(KThickness0 + index);
        public static string Shortcut(ShortcutKey key) => T(KShortcut0 + (int)key);
        public static string HighVisibilityLabel => T(KHighVisibilityLabel);
        public static string HighVisibilityTip => T(KHighVisibilityTip);
        public static string SheetColorLabel => T(KSheetColorLabel);
        public static string SheetColorTip => T(KSheetColorTip);
        public static string ClearSheetColorLabel => T(KClearSheetColorLabel);
        public static string FlashLabel => T(KFlashLabel);
        public static string FlashTip => T(KFlashTip);
        public static string EditingLabel => T(KEditingLabel);
        public static string EditingTip => T(KEditingTip);
        public static string DataOnlyLabel => T(KDataOnlyLabel);
        public static string DataOnlyTip => T(KDataOnlyTip);
        public static string HeadingsLabel => T(KHeadingsLabel);
        public static string HeadingsTip => T(KHeadingsTip);
        public static string LabelsLabel => T(KLabelsLabel);
        public static string LabelsTip => T(KLabelsTip);
        public static string AlwaysLabel => T(KAlwaysLabel);
        public static string SearchOnlyLabel => T(KSearchOnlyLabel);
        public static string SearchOnlyTip => T(KSearchOnlyTip);
        public static string SelectionLabel => T(KSelectionLabel);
        public static string SelectionTip => T(KSelectionTip);
        public static string CellBorderLabel => T(KCellBorderLabel);
        public static string CellBorderTip => T(KCellBorderTip);

        public static string GroupNavigate => T(KGroupNavigate);
        public static string BackLabel => T(KBackLabel);
        public static string BackTip => T(KBackTip);
        public static string ForwardLabel => T(KForwardLabel);
        public static string ForwardTip => T(KForwardTip);
        public static string PinLabel => T(KPinLabel);
        public static string PinTip => T(KPinTip);
        public static string GoToPinLabel => T(KGoToPinLabel);
        public static string GoToPinTip => T(KGoToPinTip);
        public static string HistoryKeysLabel => T(KHistoryKeysLabel);
        public static string HistoryKeysTip => T(KHistoryKeysTip);

        public static string Opacity(int index) => T(KOpacity0 + index);

        public static string Color(int index) => T(KColor0 + index);
    }
}

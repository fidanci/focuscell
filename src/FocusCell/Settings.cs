using Microsoft.Win32;

namespace FocusCell
{
    internal enum HighlightMode { Both = 0, Row = 1, Column = 2 }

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
        public static byte Alpha { get; private set; } = DefaultAlpha;
        public static HighlightMode Mode { get; private set; } = HighlightMode.Both;
        /// <summary>Ctrl+Shift+Q toggles the highlight. Off by default so no Excel key is taken unasked.</summary>
        public static bool Shortcut { get; private set; }

        public static void Load()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (key == null) return;
                Enabled = Read(key, nameof(Enabled), 1) != 0;
                Color = Read(key, nameof(Color), DefaultColor) & 0xFFFFFF;
                Alpha = (byte)(Read(key, nameof(Alpha), DefaultAlpha) & 0xFF);
                int mode = Read(key, nameof(Mode), 0);
                Mode = mode >= 0 && mode <= 2 ? (HighlightMode)mode : HighlightMode.Both;
                Shortcut = Read(key, nameof(Shortcut), 0) != 0;
            }
        }

        public static void SetEnabled(bool value) { Enabled = value; Write(nameof(Enabled), value ? 1 : 0); }
        public static void SetColor(int rgb) { Color = rgb & 0xFFFFFF; Write(nameof(Color), Color); }
        public static void SetAlpha(byte value) { Alpha = value; Write(nameof(Alpha), value); }
        public static void SetMode(HighlightMode value) { Mode = value; Write(nameof(Mode), (int)value); }
        public static void SetShortcut(bool value) { Shortcut = value; Write(nameof(Shortcut), value ? 1 : 0); }

        /// <summary>Back to the defaults; the on/off state is kept.</summary>
        public static void ResetLook()
        {
            SetColor(DefaultColor);
            SetAlpha(DefaultAlpha);
            SetMode(HighlightMode.Both);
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

using Microsoft.Win32;

namespace FocusCell
{
    /// <summary>User preferences, stored per user in HKCU so nothing is written into workbooks.</summary>
    internal static class Settings
    {
        private const string KeyPath = @"Software\FocusCell";

        // Provisional default; to be matched to Excel's own Focus Cell color.
        public const int DefaultColor = 0x4EA72E;
        public const byte DefaultAlpha = 64;

        public static bool Enabled { get; private set; } = true;
        public static int Color { get; private set; } = DefaultColor;
        public static byte Alpha { get; private set; } = DefaultAlpha;

        public static void Load()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (key == null) return;
                Enabled = (int)key.GetValue(nameof(Enabled), 1) != 0;
                Color = (int)key.GetValue(nameof(Color), DefaultColor) & 0xFFFFFF;
                Alpha = (byte)((int)key.GetValue(nameof(Alpha), (int)DefaultAlpha) & 0xFF);
            }
        }

        public static void SetEnabled(bool value)
        {
            Enabled = value;
            Write(nameof(Enabled), value ? 1 : 0);
        }

        public static void SetColor(int rgb)
        {
            Color = rgb & 0xFFFFFF;
            Write(nameof(Color), Color);
        }

        private static void Write(string name, int value)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
                key.SetValue(name, value, RegistryValueKind.DWord);
        }
    }
}

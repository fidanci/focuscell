using Microsoft.Win32;

namespace FocusCell
{
    /// <summary>User preferences, stored per user in HKCU so nothing is written into workbooks.</summary>
    internal static class Settings
    {
        private const string KeyPath = @"Software\FocusCell";

        public static bool Enabled { get; private set; } = true;

        public static void Load()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (key == null) return;
                Enabled = (int)key.GetValue(nameof(Enabled), 1) != 0;
            }
        }

        public static void SetEnabled(bool value)
        {
            Enabled = value;
            using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
            {
                key.SetValue(nameof(Enabled), value ? 1 : 0, RegistryValueKind.DWord);
            }
        }
    }
}

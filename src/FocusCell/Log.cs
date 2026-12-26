using System;
using System.Diagnostics;
using System.IO;

namespace FocusCell
{
    /// <summary>Debug-build trace to %TEMP%\FocusCell.log. Compiled out of Release builds.</summary>
    internal static class Log
    {
        [Conditional("DEBUG")]
        public static void Write(string message) =>
            File.AppendAllText(Path.Combine(Path.GetTempPath(), "FocusCell.log"),
                DateTime.Now.ToString("HH:mm:ss.fff ") + message + Environment.NewLine);
    }
}

using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace FocusCell
{
    /// <summary>Excel-DNA entry point. Excel calls AutoOpen when the add-in loads and AutoClose when it unloads.</summary>
    public sealed class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            Settings.Load();
            Exclusions.Load();
            SheetColors.Load();
            Log.Write("AutoOpen " + Updater.CurrentVersion);
            Updater.Start();
            // Wait until Excel is ready for object-model calls before hooking events.
            ExcelAsyncUtil.QueueAsMacro(() => Controller.Start((Excel.Application)ExcelDnaUtil.Application));
        }

        public void AutoClose()
        {
            Log.Write("AutoClose");
            Controller.Stop();
        }

        /// <summary>Turns the highlight on or off. Also the target for a keyboard shortcut.</summary>
        [ExcelCommand(Name = "FocusCell.Toggle")]
        public static void Toggle()
        {
            Settings.SetEnabled(!Settings.Enabled);
            Controller.Instance?.ApplySettings();
            Ribbon.Invalidate();
        }

        /// <summary>Shows the next of row and column, row only, column only (Ctrl+Shift+M).</summary>
        [ExcelCommand(Name = "FocusCell.NextMode")]
        public static void NextMode()
        {
            Settings.SetMode((HighlightMode)(((int)Settings.Mode + 1) % 3));
            Settings.SetEnabled(true);
            Controller.Instance?.ApplySettings();
            Ribbon.Invalidate();
        }

        /// <summary>Moves the highlight to the next color of the palette (Ctrl+Shift+C).</summary>
        [ExcelCommand(Name = "FocusCell.NextColor")]
        public static void NextColor()
        {
            Settings.SetColor(Ribbon.NextColor(Settings.Color));
            Settings.SetEnabled(true);
            Controller.Instance?.ApplySettings();
            Ribbon.Invalidate();
        }

        /// <summary>Goes back to where the active cell was before the last jump (Alt+Left, while chosen).</summary>
        [ExcelCommand(Name = "FocusCell.Back")]
        public static void Back() => Controller.Instance?.Back();

        /// <summary>Goes forward again after Back (Alt+Right, while chosen).</summary>
        [ExcelCommand(Name = "FocusCell.Forward")]
        public static void Forward() => Controller.Instance?.Forward();

#if DEBUG
        /// <summary>Dev builds only: brings the FocusCell tab to the front for UI checks.</summary>
        [ExcelCommand(Name = "FocusCell.Dev.ShowTab")]
        public static void ShowTab() => Ribbon.ActivateTab();

        /// <summary>Dev builds only: re-reads the settings from the registry, for scripted demos and tests.</summary>
        [ExcelCommand(Name = "FocusCell.Dev.Reload")]
        public static void Reload()
        {
            Settings.Load();
            Exclusions.Load();
            SheetColors.Load();
            Controller.Instance?.ApplySettings();
            Ribbon.Invalidate();
        }
#endif
    }
}

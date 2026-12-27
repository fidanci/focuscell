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

#if DEBUG
        /// <summary>Dev builds only: brings the FocusCell tab to the front for UI checks.</summary>
        [ExcelCommand(Name = "FocusCell.Dev.ShowTab")]
        public static void ShowTab() => Ribbon.ActivateTab();

        /// <summary>Dev builds only: re-reads the settings from the registry, for scripted demos.</summary>
        [ExcelCommand(Name = "FocusCell.Dev.Reload")]
        public static void Reload()
        {
            Settings.Load();
            Controller.Instance?.ApplySettings();
            Ribbon.Invalidate();
        }
#endif
    }
}

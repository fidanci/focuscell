using ExcelDna.Integration;

namespace FocusCell
{
    /// <summary>Excel-DNA entry point. Excel calls AutoOpen when the add-in loads and AutoClose when it unloads.</summary>
    public sealed class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            Settings.Load();
        }

        public void AutoClose()
        {
        }
    }
}

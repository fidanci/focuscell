using System.Runtime.InteropServices;
using ExcelDna.Integration.CustomUI;

namespace FocusCell
{
    /// <summary>The "FocusCell" ribbon tab. Uses the 2006 customUI schema so it works from Excel 2007 on.</summary>
    [ComVisible(true)]
    public sealed class Ribbon : ExcelRibbon
    {
        public override string GetCustomUI(string ribbonId) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab id='FocusCellTab' label='FocusCell'>
        <group id='HighlightGroup' getLabel='GetLabel'>
          <toggleButton id='ToggleHighlight' size='large' imageMso='TableSelectCell'
                        getLabel='GetLabel' getScreentip='GetScreentip'
                        getPressed='GetPressed' onAction='OnToggle' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        private static IRibbonUI _ui;

        public void OnLoad(IRibbonUI ui) => _ui = ui;

        public static void Invalidate() => _ui?.Invalidate();

        public string GetLabel(IRibbonControl control) =>
            control.Id == "HighlightGroup" ? Strings.GroupHighlight : Strings.ToggleLabel;

        public string GetScreentip(IRibbonControl control) => Strings.ToggleTip;

        public bool GetPressed(IRibbonControl control) => Settings.Enabled;

        public void OnToggle(IRibbonControl control, bool pressed)
        {
            Settings.SetEnabled(pressed);
            Controller.Instance?.Refresh();
        }
    }
}

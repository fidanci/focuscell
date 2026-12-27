using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace FocusCell
{
    /// <summary>The "FocusCell" ribbon tab. Uses the 2006 customUI schema so it works from Excel 2007 on.</summary>
    [ComVisible(true)]
    public sealed class Ribbon : ExcelRibbon
    {
        private static readonly int[] Colors = { Settings.DefaultColor, 0x0078D4, 0x00B7C3, 0x8764B8, 0xE3008C, 0xE81123, 0xFF8C00, 0xFFC000 };
        private static readonly byte[] Opacities = { 38, Settings.DefaultAlpha, 80, 110 };
        private static readonly HighlightMode[] Modes = { HighlightMode.Both, HighlightMode.Row, HighlightMode.Column };
        private static readonly HighlightStyle[] Styles = { HighlightStyle.Fill, HighlightStyle.Lines };

        public override string GetCustomUI(string ribbonId) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab id='FocusCellTab' label='FocusCell'>
        <group id='HighlightGroup' getLabel='GetLabel'>
          <splitButton id='HighlightSplit' size='large'>
            <toggleButton id='ToggleHighlight' getImage='GetImage'
                          getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                          getPressed='GetPressed' onAction='OnToggle' />
            <menu id='HighlightMenu'>
              <toggleButton id='AlwaysItem' getLabel='GetLabel' getPressed='GetPressed' onAction='OnToggle' />
              <toggleButton id='SearchOnlyItem' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                            getPressed='GetPressed' onAction='OnToggle' />
            </menu>
          </splitButton>
          <gallery id='ColorGallery' size='large' columns='4' itemWidth='16' itemHeight='16'
                   getImage='GetImage' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                   getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                   getItemImage='GetItemImage' getSelectedItemIndex='GetSelectedIndex' onAction='OnSelect'>
            <button id='MoreColors' getLabel='GetLabel' imageMso='FontColorMoreColorsDialog' onAction='OnMoreColors' />
          </gallery>
          <gallery id='ColumnColorGallery' size='large' columns='3' itemWidth='16' itemHeight='16'
                   getImage='GetImage' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                   getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                   getItemImage='GetItemImage' getSelectedItemIndex='GetSelectedIndex' onAction='OnSelect'>
            <button id='MoreColumnColors' getLabel='GetLabel' imageMso='FontColorMoreColorsDialog' onAction='OnMoreColors' />
          </gallery>
          <dropDown id='OpacityDropDown' getLabel='GetLabel' sizeString='WWWWWWWWWWWW'
                    getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                    getSelectedItemIndex='GetSelectedIndex' onAction='OnSelect' />
          <dropDown id='ModeDropDown' getLabel='GetLabel' sizeString='WWWWWWWWWWWW'
                    getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                    getSelectedItemIndex='GetSelectedIndex' onAction='OnSelect' />
          <dropDown id='StyleDropDown' getLabel='GetLabel' sizeString='WWWWWWWWWWWW'
                    getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                    getSelectedItemIndex='GetSelectedIndex' onAction='OnSelect' />
          <checkBox id='SheetOffCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' getEnabled='GetEnabled' onAction='OnToggle' />
          <checkBox id='BookOffCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' getEnabled='GetEnabled' onAction='OnToggle' />
          <checkBox id='SelectionCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='HeadingsCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='CellBorderCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='ShortcutCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <button id='ResetLook' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                  imageMso='Undo' onAction='OnReset' />
          <checkBox id='AutoUpdateCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        private static IRibbonUI _ui;

        public void OnLoad(IRibbonUI ui) => _ui = ui;

        public static void Invalidate() => _ui?.Invalidate();

        /// <summary>
        /// Excel is closing. It does not call the add-in's AutoClose on exit, so release the event
        /// connections, hooks and windows here; held open, they keep the Excel process alive.
        /// </summary>
        public override void OnBeginShutdown(ref Array custom)
        {
            Log.Write("OnBeginShutdown");
            Controller.Stop();
            base.OnBeginShutdown(ref custom);
        }

        public override void OnDisconnection(ExcelDna.Integration.Extensibility.ext_DisconnectMode removeMode, ref Array custom)
        {
            Controller.Stop();
            base.OnDisconnection(removeMode, ref custom);
        }

#if DEBUG
        public static void ActivateTab() => _ui?.ActivateTab("FocusCellTab");
#endif

        public string GetLabel(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "HighlightGroup": return Strings.GroupHighlight;
                case "ToggleHighlight": return Strings.ToggleLabel;
                case "ColorGallery": return Strings.ColorLabel;
                case "MoreColors":
                case "MoreColumnColors": return Strings.MoreColors;
                case "ColumnColorGallery": return Strings.ColumnColorLabel;
                case "OpacityDropDown": return Strings.OpacityLabel;
                case "ModeDropDown": return Strings.ModeLabel;
                case "StyleDropDown": return Strings.StyleLabel;
                case "CellBorderCheck": return Strings.CellBorderLabel;
                case "SelectionCheck": return Strings.SelectionLabel;
                case "HeadingsCheck": return Strings.HeadingsLabel;
                case "AlwaysItem": return Strings.AlwaysLabel;
                case "SearchOnlyItem": return Strings.SearchOnlyLabel;
                case "SheetOffCheck": return Strings.SheetOffLabel;
                case "BookOffCheck": return Strings.BookOffLabel;
                case "ResetLook": return Strings.ResetLabel;
                case "ShortcutCheck": return Strings.ShortcutLabel;
                case "AutoUpdateCheck": return Strings.AutoUpdateLabel;
                default: return string.Empty;
            }
        }

        public string GetSupertip(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "ToggleHighlight": return Strings.ToggleTip;
                case "ColorGallery": return Strings.ColorTip;
                case "ColumnColorGallery": return Strings.ColumnColorTip;
                case "ResetLook": return Strings.ResetTip;
                case "CellBorderCheck": return Strings.CellBorderTip;
                case "SelectionCheck": return Strings.SelectionTip;
                case "HeadingsCheck": return Strings.HeadingsTip;
                case "SearchOnlyItem": return Strings.SearchOnlyTip;
                case "SheetOffCheck": return Strings.SheetOffTip;
                case "BookOffCheck": return Strings.BookOffTip;
                case "ShortcutCheck": return Strings.ShortcutTip;
                case "AutoUpdateCheck": return AutoUpdateTip();
                default: return string.Empty;
            }
        }

        public object GetImage(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "ColorGallery": return Icons.Swatch(Settings.Color, 32);
                case "ColumnColorGallery": return Icons.Swatch(Settings.EffectiveColumnColor, 32);
                default: return Icons.Crosshair(Settings.Color, Settings.EffectiveColumnColor, Settings.Alpha);
            }
        }

        public bool GetPressed(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "ShortcutCheck": return Settings.Shortcut;
                case "AutoUpdateCheck": return Settings.AutoUpdate;
                case "CellBorderCheck": return Settings.CellBorder;
                case "SelectionCheck": return Settings.WholeSelection;
                case "HeadingsCheck": return Settings.Headings;
                case "AlwaysItem": return !Settings.SearchOnly;
                case "SearchOnlyItem": return Settings.SearchOnly;
                case "SheetOffCheck":
                    return ActiveSheet(out string book, out string sheet) &&
                           (Exclusions.Current.IsWorkbookOff(book) || Exclusions.Current.IsSheetOff(book, sheet));
                case "BookOffCheck": return ActiveSheet(out string b, out _) && Exclusions.Current.IsWorkbookOff(b);
                default: return Settings.Enabled;
            }
        }

        /// <summary>The off check boxes need a worksheet; the sheet one is moot while the workbook is off.</summary>
        public bool GetEnabled(IRibbonControl control)
        {
            if (!ActiveSheet(out string book, out _)) return false;
            return control.Id != "SheetOffCheck" || !Exclusions.Current.IsWorkbookOff(book);
        }

        private static bool ActiveSheet(out string book, out string sheet)
        {
            book = sheet = null;
            try
            {
                if (Controller.Instance == null || !Controller.Instance.TryGetActiveSheet(out var wb, out sheet)) return false;
                book = wb.FullName;
                return true;
            }
            catch (System.Runtime.InteropServices.COMException)
            {
                return false; // Excel busy
            }
        }

        private static void SetOff(bool workbook, bool off)
        {
            try
            {
                if (Controller.Instance == null || !Controller.Instance.TryGetActiveSheet(out var wb, out string sheet)) return;
                bool saved = wb.Path.Length > 0;
                if (workbook) Exclusions.Current.SetWorkbookOff(wb.FullName, saved, off);
                else Exclusions.Current.SetSheetOff(wb.FullName, saved, sheet, off);
            }
            catch (System.Runtime.InteropServices.COMException)
            {
                // Excel busy: nothing changed; the check box shows the real state again below.
            }
        }

        /// <summary>The active sheet changed: the off check boxes may need another state.</summary>
        public static void InvalidateExclusions()
        {
            _ui?.InvalidateControl("SheetOffCheck");
            _ui?.InvalidateControl("BookOffCheck");
        }

        private static string AutoUpdateTip()
        {
            var current = Updater.CurrentVersion;
            string version = current.Major + "." + current.Minor + "." + current.Build;
            string status = Updater.PendingVersion != null ? Strings.UpdatePending(Updater.PendingVersion) : Strings.VersionLine(version);
            return Strings.AutoUpdateTip + "\n\n" + status;
        }

        public int GetItemCount(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "ColorGallery": return Colors.Length;
                case "ColumnColorGallery": return Colors.Length + 1; // "Same as row" first
                case "OpacityDropDown": return Opacities.Length;
                case "StyleDropDown": return Styles.Length;
                default: return Modes.Length;
            }
        }

        public string GetItemId(IRibbonControl control, int index) => control.Id + index;

        public string GetItemLabel(IRibbonControl control, int index)
        {
            switch (control.Id)
            {
                case "ColorGallery": return Strings.Color(index);
                case "ColumnColorGallery": return index == 0 ? Strings.SameAsRow : Strings.Color(index - 1);
                case "OpacityDropDown": return Strings.Opacity(index);
                case "StyleDropDown": return Strings.Style(Styles[index]);
                default: return Strings.Mode(Modes[index]);
            }
        }

        public object GetItemImage(IRibbonControl control, int index)
        {
            if (control.Id != "ColumnColorGallery") return Icons.Swatch(Colors[index]);
            return index == 0 ? Icons.Crosshair(Settings.Color, Settings.Alpha) : Icons.Swatch(Colors[index - 1]);
        }

        public int GetSelectedIndex(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "ColorGallery": return Array.IndexOf(Colors, Settings.Color);
                case "ColumnColorGallery":
                    if (Settings.ColumnColor == Settings.SameAsRow) return 0;
                    int i = Array.IndexOf(Colors, Settings.ColumnColor);
                    return i < 0 ? -1 : i + 1;
                case "OpacityDropDown": return Math.Max(0, Array.IndexOf(Opacities, Settings.Alpha));
                case "StyleDropDown": return Math.Max(0, Array.IndexOf(Styles, Settings.Style));
                default: return Math.Max(0, Array.IndexOf(Modes, Settings.Mode));
            }
        }

        public void OnToggle(IRibbonControl control, bool pressed)
        {
            switch (control.Id)
            {
                case "ShortcutCheck": Settings.SetShortcut(pressed); break;
                case "AutoUpdateCheck": Settings.SetAutoUpdate(pressed); break;
                case "CellBorderCheck": Settings.SetCellBorder(pressed); break;
                case "SelectionCheck": Settings.SetWholeSelection(pressed); break;
                case "HeadingsCheck": Settings.SetHeadings(pressed); break;
                // The two menu items act as a choice: picking one also turns the highlight on.
                case "AlwaysItem": Settings.SetSearchOnly(false); Settings.SetEnabled(true); break;
                case "SearchOnlyItem": Settings.SetSearchOnly(true); Settings.SetEnabled(true); break;
                case "SheetOffCheck": SetOff(false, pressed); break;
                case "BookOffCheck": SetOff(true, pressed); break;
                default: Settings.SetEnabled(pressed); break;
            }
            Changed();
        }

        public void OnSelect(IRibbonControl control, string selectedId, int index)
        {
            switch (control.Id)
            {
                case "ColorGallery": Settings.SetColor(Colors[index]); break;
                case "ColumnColorGallery": Settings.SetColumnColor(index == 0 ? Settings.SameAsRow : Colors[index - 1]); break;
                case "OpacityDropDown": Settings.SetAlpha(Opacities[index]); break;
                case "StyleDropDown": Settings.SetStyle(Styles[index]); break;
                default: Settings.SetMode(Modes[index]); break;
            }
            Changed();
        }

        public void OnMoreColors(IRibbonControl control)
        {
            bool column = control.Id == "MoreColumnColors";
            int c = column ? Settings.EffectiveColumnColor : Settings.Color;
            using (var dialog = new ColorDialog { FullOpen = true, AnyColor = true })
            {
                dialog.Color = System.Drawing.Color.FromArgb((c >> 16) & 0xFF, (c >> 8) & 0xFF, c & 0xFF);
                if (dialog.ShowDialog(new ExcelWindow()) != DialogResult.OK) return;
                int rgb = (dialog.Color.R << 16) | (dialog.Color.G << 8) | dialog.Color.B;
                if (column) Settings.SetColumnColor(rgb);
                else Settings.SetColor(rgb);
            }
            Changed();
        }

        public void OnReset(IRibbonControl control)
        {
            Settings.ResetLook();
            Changed();
        }

        private static void Changed()
        {
            Controller.Instance?.ApplySettings();
            Invalidate();
        }

        /// <summary>Makes Excel's main window the owner of dialogs.</summary>
        private sealed class ExcelWindow : IWin32Window
        {
            public IntPtr Handle => ExcelDnaUtil.WindowHandle;
        }
    }
}

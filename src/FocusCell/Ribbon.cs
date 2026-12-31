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
        private static readonly HighlightStyle[] Styles = { HighlightStyle.Fill, HighlightStyle.Lines, HighlightStyle.FillAndLines, HighlightStyle.Dim };
        private static readonly LineThickness[] Thicknesses = { LineThickness.Thin, LineThickness.Medium, LineThickness.Thick };
        private static readonly ShortcutKey[] Shortcuts = { ShortcutKey.None, ShortcutKey.CtrlShiftQ, ShortcutKey.CtrlShiftH, ShortcutKey.CtrlShiftY };

        /// <summary>The palette color after this one (the first after a custom color).</summary>
        internal static int NextColor(int rgb) => Colors[(Array.IndexOf(Colors, rgb) + 1) % Colors.Length];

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
            <button id='SheetColor' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getEnabled='GetEnabled' onAction='OnMoreColors' />
            <button id='ClearSheetColor' getLabel='GetLabel' getEnabled='GetEnabled' onAction='OnClearSheetColor' />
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
          <dropDown id='ThicknessDropDown' getLabel='GetLabel' sizeString='WWWWWWWWWWWW'
                    getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                    getSelectedItemIndex='GetSelectedIndex' onAction='OnSelect' />
          <dropDown id='ShortcutDropDown' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    sizeString='WWWWWWWWWWWW'
                    getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                    getSelectedItemIndex='GetSelectedIndex' onAction='OnSelect' />
          <button id='HighVisibility' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                  getImage='GetImage' onAction='OnHighVisibility' />
          <checkBox id='SheetOffCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' getEnabled='GetEnabled' onAction='OnToggle' />
          <checkBox id='BookOffCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' getEnabled='GetEnabled' onAction='OnToggle' />
          <checkBox id='SelectionCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='HeadingsCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='LabelsCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='CellBorderCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='FlashCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='EditingCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='DataOnlyCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <button id='ResetLook' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                  imageMso='Undo' onAction='OnReset' />
          <checkBox id='AutoUpdateCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                    getPressed='GetPressed' onAction='OnToggle' />
          <button id='CheckUpdates' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                  imageMso='Refresh' onAction='OnCheckUpdates' />
        </group>
        <group id='NavigateGroup' getLabel='GetLabel'>
          <button id='BackButton' size='large' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                  getImage='GetImage' getEnabled='GetEnabled' onAction='OnNavigate' />
          <button id='ForwardButton' size='large' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                  getImage='GetImage' getEnabled='GetEnabled' onAction='OnNavigate' />
          <splitButton id='PinSplit' size='large'>
            <toggleButton id='PinToggle' getImage='GetImage'
                          getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                          getPressed='GetPressed' onAction='OnToggle' />
            <menu id='PinMenu'>
              <button id='GoToPin' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
                      getEnabled='GetEnabled' onAction='OnNavigate' />
            </menu>
          </splitButton>
          <checkBox id='HistoryKeysCheck' getLabel='GetLabel' getScreentip='GetLabel' getSupertip='GetSupertip'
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
                case "SheetColor": return Strings.SheetColorLabel;
                case "ClearSheetColor": return Strings.ClearSheetColorLabel;
                case "ThicknessDropDown": return Strings.ThicknessLabel;
                case "ShortcutDropDown": return Strings.ShortcutLabel;
                case "HighVisibility": return Strings.HighVisibilityLabel;
                case "FlashCheck": return Strings.FlashLabel;
                case "EditingCheck": return Strings.EditingLabel;
                case "DataOnlyCheck": return Strings.DataOnlyLabel;
                case "ColumnColorGallery": return Strings.ColumnColorLabel;
                case "OpacityDropDown": return Strings.OpacityLabel;
                case "ModeDropDown": return Strings.ModeLabel;
                case "StyleDropDown": return Strings.StyleLabel;
                case "CellBorderCheck": return Strings.CellBorderLabel;
                case "SelectionCheck": return Strings.SelectionLabel;
                case "HeadingsCheck": return Strings.HeadingsLabel;
                case "LabelsCheck": return Strings.LabelsLabel;
                case "AlwaysItem": return Strings.AlwaysLabel;
                case "SearchOnlyItem": return Strings.SearchOnlyLabel;
                case "SheetOffCheck": return Strings.SheetOffLabel;
                case "BookOffCheck": return Strings.BookOffLabel;
                case "ResetLook": return Strings.ResetLabel;
                case "AutoUpdateCheck": return Strings.AutoUpdateLabel;
                case "CheckUpdates": return Strings.CheckUpdatesLabel;
                case "NavigateGroup": return Strings.GroupNavigate;
                case "BackButton": return Strings.BackLabel;
                case "ForwardButton": return Strings.ForwardLabel;
                case "PinToggle": return Strings.PinLabel;
                case "GoToPin": return Strings.GoToPinLabel;
                case "HistoryKeysCheck": return Strings.HistoryKeysLabel;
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
                case "LabelsCheck": return Strings.LabelsTip;
                case "SearchOnlyItem": return Strings.SearchOnlyTip;
                case "SheetOffCheck": return Strings.SheetOffTip;
                case "BookOffCheck": return Strings.BookOffTip;
                case "ShortcutDropDown": return Strings.ShortcutTip;
                case "SheetColor": return Strings.SheetColorTip;
                case "HighVisibility": return Strings.HighVisibilityTip;
                case "FlashCheck": return Strings.FlashTip;
                case "EditingCheck": return Strings.EditingTip;
                case "DataOnlyCheck": return Strings.DataOnlyTip;
                case "AutoUpdateCheck": return AutoUpdateTip();
                case "CheckUpdates": return Strings.CheckUpdatesTip + "\n\n" + VersionStatus();
                case "BackButton": return Strings.BackTip;
                case "ForwardButton": return Strings.ForwardTip;
                case "PinToggle": return Strings.PinTip;
                case "GoToPin": return Strings.GoToPinTip;
                case "HistoryKeysCheck": return Strings.HistoryKeysTip;
                default: return string.Empty;
            }
        }

        public object GetImage(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "ColorGallery": return Icons.Swatch(Settings.Color, 32);
                case "ColumnColorGallery": return Icons.Swatch(Settings.EffectiveColumnColor, 32);
                case "HighVisibility": return Icons.Crosshair(Settings.Color, Settings.EffectiveColumnColor, Settings.HighVisibilityAlpha);
                case "BackButton": return Icons.Arrow(true);
                case "ForwardButton": return Icons.Arrow(false);
                case "PinToggle": return Icons.Crosshair(Controller.PinColorFor(Settings.Color), 110);
                default: return Icons.Crosshair(Settings.Color, Settings.EffectiveColumnColor, Settings.Alpha);
            }
        }

        public bool GetPressed(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "FlashCheck": return Settings.Flash;
                case "EditingCheck": return Settings.HideWhileEditing;
                case "DataOnlyCheck": return Settings.DataOnly;
                case "AutoUpdateCheck": return Settings.AutoUpdate;
                case "CellBorderCheck": return Settings.CellBorder;
                case "SelectionCheck": return Settings.WholeSelection;
                case "HeadingsCheck": return Settings.Headings;
                case "LabelsCheck": return Settings.HeaderLabels;
                case "HistoryKeysCheck": return Settings.HistoryKeys;
                case "PinToggle": return Controller.Instance?.Pinned == true;
                case "AlwaysItem": return !Settings.SearchOnly;
                case "SearchOnlyItem": return Settings.SearchOnly;
                case "SheetOffCheck":
                    return ActiveSheet(out string book, out string sheet) &&
                           (Exclusions.Current.IsWorkbookOff(book) || Exclusions.Current.IsSheetOff(book, sheet));
                case "BookOffCheck": return ActiveSheet(out string b, out _) && Exclusions.Current.IsWorkbookOff(b);
                default: return Settings.Enabled;
            }
        }

        /// <summary>
        /// The off check boxes and the sheet color need a worksheet; the sheet one is moot while the
        /// workbook is off, and a sheet color can only be removed from a sheet that has one.
        /// </summary>
        public bool GetEnabled(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "BackButton": return Controller.Instance?.CanGoBack == true;
                case "ForwardButton": return Controller.Instance?.CanGoForward == true;
                case "GoToPin": return Controller.Instance?.Pinned == true;
            }
            if (!ActiveSheet(out string book, out string sheet)) return false;
            switch (control.Id)
            {
                case "SheetOffCheck": return !Exclusions.Current.IsWorkbookOff(book);
                case "ClearSheetColor": return SheetColors.Current.Get(book, sheet) != SheetColors.None;
                default: return true;
            }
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

        /// <summary>Back, Forward and Go to Pinned Cell.</summary>
        public void OnNavigate(IRibbonControl control)
        {
            Controller controller = Controller.Instance;
            if (controller == null) return;
            try
            {
                switch (control.Id)
                {
                    case "BackButton": controller.Back(); break;
                    case "ForwardButton": controller.Forward(); break;
                    default: controller.GoToPin(); break;
                }
            }
            catch (COMException)
            {
                // Excel busy: nothing moved.
            }
        }

        /// <summary>The jump history or the pin changed: Back, Forward and the pin may need another state.</summary>
        public static void InvalidateNavigation()
        {
            _ui?.InvalidateControl("BackButton");
            _ui?.InvalidateControl("ForwardButton");
            _ui?.InvalidateControl("PinToggle");
            _ui?.InvalidateControl("GoToPin");
        }

        /// <summary>The active sheet changed: the off check boxes may need another state.</summary>
        public static void InvalidateExclusions()
        {
            _ui?.InvalidateControl("SheetOffCheck");
            _ui?.InvalidateControl("BookOffCheck");
            _ui?.InvalidateControl("ColorGallery");
        }

        private static string AutoUpdateTip() => Strings.AutoUpdateTip + "\n\n" + VersionStatus();

        /// <summary>The installed version, or the update waiting for Excel to restart.</summary>
        private static string VersionStatus() =>
            Updater.PendingVersion != null ? Strings.UpdatePending(Updater.PendingVersion) : Strings.VersionLine(CurrentVersionText);

        private static string CurrentVersionText
        {
            get
            {
                var current = Updater.CurrentVersion;
                return current.Major + "." + current.Minor + "." + current.Build;
            }
        }

        public int GetItemCount(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "ColorGallery": return Colors.Length;
                case "ColumnColorGallery": return Colors.Length + 1; // "Same as row" first
                case "OpacityDropDown": return Opacities.Length;
                case "StyleDropDown": return Styles.Length;
                case "ThicknessDropDown": return Thicknesses.Length;
                case "ShortcutDropDown": return Shortcuts.Length;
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
                case "ThicknessDropDown": return Strings.Thickness(index);
                case "ShortcutDropDown": return Strings.Shortcut(Shortcuts[index]);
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
                case "ThicknessDropDown": return Math.Max(0, Array.IndexOf(Thicknesses, Settings.Thickness));
                case "ShortcutDropDown": return Math.Max(0, Array.IndexOf(Shortcuts, Settings.Shortcut));
                default: return Math.Max(0, Array.IndexOf(Modes, Settings.Mode));
            }
        }

        public void OnToggle(IRibbonControl control, bool pressed)
        {
            switch (control.Id)
            {
                case "FlashCheck": Settings.SetFlash(pressed); break;
                case "EditingCheck": Settings.SetHideWhileEditing(pressed); break;
                case "DataOnlyCheck": Settings.SetDataOnly(pressed); break;
                case "AutoUpdateCheck": Settings.SetAutoUpdate(pressed); break;
                case "CellBorderCheck": Settings.SetCellBorder(pressed); break;
                case "SelectionCheck": Settings.SetWholeSelection(pressed); break;
                case "HeadingsCheck": Settings.SetHeadings(pressed); break;
                case "LabelsCheck": Settings.SetHeaderLabels(pressed); break;
                case "HistoryKeysCheck": Settings.SetHistoryKeys(pressed); break;
                case "PinToggle": Controller.Instance?.TogglePin(); return;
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
                case "ThicknessDropDown": Settings.SetThickness(Thicknesses[index]); break;
                case "ShortcutDropDown": Settings.SetShortcut(Shortcuts[index]); break;
                default: Settings.SetMode(Modes[index]); break;
            }
            Changed();
        }

        /// <summary>
        /// The color dialog for the highlight, the column or the active sheet. The overlay shows each
        /// color as it is picked; Cancel brings back the one before.
        /// </summary>
        public void OnMoreColors(IRibbonControl control)
        {
            bool column = control.Id == "MoreColumnColors", sheetOnly = control.Id == "SheetColor";
            string book = null, sheet = null;
            bool saved = false;
            int c = column ? Settings.EffectiveColumnColor : Settings.Color;
            if (sheetOnly)
            {
                if (!ActiveSheet(out book, out sheet, out saved)) return;
                int own = SheetColors.Current.Get(book, sheet);
                if (own != SheetColors.None) c = own;
            }
            Controller controller = Controller.Instance;
            void Preview(int rgb)
            {
                if (sheetOnly || !column) controller?.Preview(rgb, sheetOnly || Settings.ColumnColor == Settings.SameAsRow ? rgb : SheetColors.None);
                else controller?.Preview(SheetColors.None, rgb);
            }
            int picked;
            using (var dialog = new PreviewColorDialog(Preview))
            {
                dialog.Color = System.Drawing.Color.FromArgb((c >> 16) & 0xFF, (c >> 8) & 0xFF, c & 0xFF);
                bool ok = dialog.ShowDialog(new ExcelWindow()) == DialogResult.OK;
                controller?.EndPreview();
                if (!ok) return;
                picked = (dialog.Color.R << 16) | (dialog.Color.G << 8) | dialog.Color.B;
            }
            if (sheetOnly) SheetColors.Current.Set(book, saved, sheet, picked);
            else if (column) Settings.SetColumnColor(picked);
            else Settings.SetColor(picked);
            Changed();
        }

        public void OnClearSheetColor(IRibbonControl control)
        {
            if (!ActiveSheet(out string book, out string sheet, out bool saved)) return;
            SheetColors.Current.Set(book, saved, sheet, SheetColors.None);
            Changed();
        }

        public void OnHighVisibility(IRibbonControl control)
        {
            Settings.HighVisibility();
            Changed();
        }

        private static bool ActiveSheet(out string book, out string sheet, out bool saved)
        {
            book = sheet = null;
            saved = false;
            try
            {
                if (Controller.Instance == null || !Controller.Instance.TryGetActiveSheet(out var wb, out sheet)) return false;
                book = wb.FullName;
                saved = wb.Path.Length > 0;
                return true;
            }
            catch (COMException)
            {
                return false; // Excel busy
            }
        }

        /// <summary>
        /// The standard color dialog, reporting each color as the user picks it: picking a swatch or
        /// typing fills the Red, Green and Blue boxes, so a change in any of them is a new color.
        /// </summary>
        private sealed class PreviewColorDialog : ColorDialog
        {
            private const int WM_COMMAND = 0x0111, EN_CHANGE = 0x0300, IdRed = 706, IdGreen = 707, IdBlue = 708;
            private readonly Action<int> _preview;

            public PreviewColorDialog(Action<int> preview)
            {
                _preview = preview;
                FullOpen = true;
                AnyColor = true;
            }

            protected override IntPtr HookProc(IntPtr hWnd, int msg, IntPtr wparam, IntPtr lparam)
            {
                long w = wparam.ToInt64();
                int id = (int)(w & 0xFFFF);
                if (msg == WM_COMMAND && ((w >> 16) & 0xFFFF) == EN_CHANGE && id >= IdRed && id <= IdBlue)
                {
                    int r = NativeMethods.GetDlgItemInt(hWnd, IdRed, out bool okR, false);
                    int g = NativeMethods.GetDlgItemInt(hWnd, IdGreen, out bool okG, false);
                    int b = NativeMethods.GetDlgItemInt(hWnd, IdBlue, out bool okB, false);
                    if (okR && okG && okB && r <= 255 && g <= 255 && b <= 255) _preview((r << 16) | (g << 8) | b);
                }
                return base.HookProc(hWnd, msg, wparam, lparam);
            }
        }

        /// <summary>Checks for an update now and says what it found; a click during a check does nothing.</summary>
        public void OnCheckUpdates(IRibbonControl control) => Updater.CheckNow(ShowUpdateResult);

        private static void ShowUpdateResult(Updater.Result result)
        {
            string text;
            var icon = MessageBoxIcon.Information;
            switch (result)
            {
                case Updater.Result.Installed: text = Strings.UpdatePending(Updater.PendingVersion); break;
                case Updater.Result.UpToDate: text = Strings.UpToDate(CurrentVersionText); break;
                default: text = Strings.UpdateFailed; icon = MessageBoxIcon.Warning; break;
            }
            MessageBox.Show(new ExcelWindow(), text, "FocusCell", MessageBoxButtons.OK, icon);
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

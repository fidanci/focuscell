# Dev helper: starts real Microsoft Excel and returns its COM Application object
# by window handle, so it works even when the Excel.Application ProgID points elsewhere.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class XlHost {
    [DllImport("oleacc.dll")]
    static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.IDispatch)] out object obj);
    [DllImport("user32.dll")] static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string c, string t);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    public static object FromProcess(int processId) {
        IntPtr main = IntPtr.Zero;
        while ((main = FindWindowEx(IntPtr.Zero, main, "XLMAIN", null)) != IntPtr.Zero) {
            uint pid; GetWindowThreadProcessId(main, out pid);
            if (pid == processId) { object app = FromMainWindow(main); if (app != null) return app; }
        }
        return null;
    }
    public static object FromMainWindow(IntPtr main) {
        IntPtr desk = FindWindowEx(main, IntPtr.Zero, "XLDESK", null);
        if (desk == IntPtr.Zero) return null;
        IntPtr grid = FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null);
        if (grid == IntPtr.Zero) return null;
        Guid iid = new Guid("00020400-0000-0000-C000-000000000046"); // IDispatch
        object win;
        if (AccessibleObjectFromWindow(grid, 0xFFFFFFF0, ref iid, out win) != 0) return null; // OBJID_NATIVEOM
        return win.GetType().InvokeMember("Application", System.Reflection.BindingFlags.GetProperty, null, win, null);
    }
}
'@

function Start-RealExcel([string]$csv) {
    $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe').'(default)'
    $p = Start-Process $exe -ArgumentList "/x","`"$csv`"" -PassThru -WindowStyle Maximized
    for ($i = 0; $i -lt 60; $i++) {
        Start-Sleep -Milliseconds 500
        $p.Refresh()
        $app = [XlHost]::FromProcess($p.Id)
        if ($app) { return @{ Process = $p; App = $app } }
    }
    throw "Excel window not found"
}

function Get-RealExcel([int]$ProcessId) {
    return [XlHost]::FromProcess($ProcessId)
}

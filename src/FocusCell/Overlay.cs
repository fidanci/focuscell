using System;
using System.Windows.Forms;
using static FocusCell.NativeMethods;

namespace FocusCell
{
    /// <summary>
    /// The crosshair: four solid, semi-transparent, click-through windows around the active cell
    /// (left and right of it on its row, above and below it in its column). Moving them is a
    /// SetWindowPos call each; nothing is redrawn per pixel and nothing touches the workbook.
    /// </summary>
    internal sealed class Overlay : IDisposable
    {
        private readonly Band[] _bands = { new Band(), new Band(), new Band(), new Band() };
        private IntPtr _owner;

        public void SetColor(int rgb, byte alpha)
        {
            foreach (var band in _bands) band.SetColor(rgb, alpha);
        }

        /// <summary>Shows up to four rectangles in screen pixels; empty ones are hidden.</summary>
        public void Show(IntPtr owner, RECT left, RECT right, RECT top, RECT bottom)
        {
            if (owner != _owner)
            {
                foreach (var band in _bands) SetOwner(band.Handle, owner);
                _owner = owner;
            }
            _bands[0].Place(left);
            _bands[1].Place(right);
            _bands[2].Place(top);
            _bands[3].Place(bottom);
        }

        public void Hide()
        {
            foreach (var band in _bands) band.Place(default);
        }

        public void Dispose()
        {
            foreach (var band in _bands) band.Dispose();
        }

        private sealed class Band : NativeWindow, IDisposable
        {
            private IntPtr _brush;
            private RECT _rect;
            private bool _visible;

            public Band()
            {
                CreateHandle(new CreateParams
                {
                    Style = WS_POPUP | WS_DISABLED,
                    ExStyle = WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW,
                });
            }

            public void SetColor(int rgb, byte alpha)
            {
                // rgb is 0xRRGGBB; GDI wants 0x00BBGGRR.
                int colorRef = ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF);
                if (_brush != IntPtr.Zero) DeleteObject(_brush);
                _brush = CreateSolidBrush(colorRef);
                SetLayeredWindowAttributes(Handle, 0, alpha, LWA_ALPHA);
                InvalidateRect(Handle, IntPtr.Zero, true);
            }

            public void Place(RECT r)
            {
                if (r.IsEmpty)
                {
                    if (_visible) { ShowWindow(Handle, SW_HIDE); _visible = false; }
                    return;
                }
                if (_visible && r.Left == _rect.Left && r.Top == _rect.Top && r.Right == _rect.Right && r.Bottom == _rect.Bottom)
                    return;
                _rect = r;
                _visible = true;
                SetWindowPos(Handle, IntPtr.Zero, r.Left, r.Top, r.Width, r.Height,
                    SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER | SWP_SHOWWINDOW);
            }

            protected override void WndProc(ref Message m)
            {
                switch (m.Msg)
                {
                    case WM_NCHITTEST:
                        m.Result = (IntPtr)HTTRANSPARENT;
                        return;
                    case WM_ERASEBKGND:
                        GetClientRect(Handle, out RECT rc);
                        FillRect(m.WParam, ref rc, _brush);
                        m.Result = (IntPtr)1;
                        return;
                    case WM_PAINT:
                        BeginPaint(Handle, out PAINTSTRUCT ps);
                        EndPaint(Handle, ref ps);
                        return;
                }
                base.WndProc(ref m);
            }

            public void Dispose()
            {
                DestroyHandle();
                if (_brush != IntPtr.Zero) { DeleteObject(_brush); _brush = IntPtr.Zero; }
            }
        }
    }
}

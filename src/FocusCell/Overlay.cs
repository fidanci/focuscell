using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using static FocusCell.NativeMethods;

namespace FocusCell
{
    /// <summary>
    /// The crosshair: semi-transparent, click-through windows around the active cell. The Fill style
    /// uses four (left and right of it on its row, above and below it in its column), the Lines style
    /// four thin ones along the edges of the row and the column, the cell border four more, two
    /// cover the column letter and the row number in the headings, and four draw the ring that
    /// flashes around the cell after a jump. The Dim style draws the four corners outside the row and
    /// the column in the fill windows.
    /// Nothing touches the workbook.
    ///
    /// Each band is a per-pixel-alpha layered window updated with UpdateLayeredWindow: position,
    /// size and content change in one call that the desktop composes as a whole, with no
    /// WM_PAINT or erase round trip. The content is a block of one premultiplied color, prepared
    /// once and reused for any size up to the largest seen.
    /// </summary>
    internal sealed class Overlay : IDisposable
    {
        /// <summary>How many windows the overlay has; <see cref="Show"/> takes one rectangle for each.</summary>
        public const int Count = 18;

        private readonly Band[] _bands = new Band[Count];
        private IntPtr _owner;

        public Overlay()
        {
            for (int i = 0; i < Count; i++) _bands[i] = new Band();
        }

        /// <summary>Sets the color and opacity of window <paramref name="index"/>.</summary>
        public void SetColor(int index, int rgb, byte alpha) => _bands[index].SetColor(rgb, alpha);

        /// <summary>Fades window <paramref name="index"/> as a whole: 255 shows it as colored, 0 not at all.</summary>
        public void SetFade(int index, byte fade) => _bands[index].SetFade(fade);

        /// <summary>Shows one rectangle in screen pixels per window; empty ones are hidden.</summary>
        public void Show(IntPtr owner, RECT[] rects)
        {
            bool rebuilt = false;
            foreach (var band in _bands) rebuilt |= band.EnsureHandle();
            if (owner != _owner || rebuilt)
            {
                foreach (var band in _bands) SetOwner(band.Handle, owner);
                _owner = owner;
            }
            for (int i = 0; i < Count; i++) _bands[i].Place(rects[i]);
            KeepAboveOwner();
        }

        /// <summary>
        /// Keeps the visible bands directly above the Excel window. Windows normally lifts owned
        /// windows with their owner, but Excel's startup brings its window forward without them,
        /// which left the bands hidden behind the grid until something re-stacked them.
        /// </summary>
        private void KeepAboveOwner()
        {
            int visible = 0, stacked = 0;
            foreach (var band in _bands) if (band.Visible) visible++;
            for (IntPtr h = GetWindow(_owner, GW_HWNDPREV); h != IntPtr.Zero && IsBand(h); h = GetWindow(h, GW_HWNDPREV))
                stacked++;
            if (stacked >= visible) return;
            foreach (var band in _bands)
            {
                if (!band.Visible) continue;
                IntPtr above = GetWindow(_owner, GW_HWNDPREV);
                if (above == band.Handle) continue;
                // Inserting after the window above the owner puts the band right on top of the owner.
                SetWindowPos(band.Handle, above, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
            }
        }

        private bool IsBand(IntPtr h)
        {
            foreach (var band in _bands) if (band.Handle == h) return true;
            return false;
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
            private RECT _rect;
            private bool _visible;
            private int _pixel; // premultiplied 0xAARRGGBB
            private byte _fade = 255;
            private IntPtr _dc, _bitmap, _oldBitmap, _bits;
            private int _bitmapWidth, _bitmapHeight;

            public bool Visible => _visible;

            public Band()
            {
                Create();
                _dc = CreateCompatibleDC(IntPtr.Zero);
            }

            private void Create() => CreateHandle(new CreateParams
            {
                Style = WS_POPUP | WS_DISABLED,
                ExStyle = WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW,
            });

            /// <summary>
            /// Windows destroys owned windows with their owner, so closing the Excel window that owned
            /// the band (a second window of a workbook, another workbook) takes the band with it.
            /// Recreates it in that case; returns true if it did.
            /// </summary>
            public bool EnsureHandle()
            {
                if (Handle != IntPtr.Zero) return false;
                Create();
                _visible = false;
                return true;
            }

            public void SetColor(int rgb, byte alpha)
            {
                int r = (((rgb >> 16) & 0xFF) * alpha + 127) / 255;
                int g = (((rgb >> 8) & 0xFF) * alpha + 127) / 255;
                int b = ((rgb & 0xFF) * alpha + 127) / 255;
                _pixel = (alpha << 24) | (r << 16) | (g << 8) | b;
                if (_bitmap != IntPtr.Zero) Fill();
                if (_visible) Update(_rect, resize: true);
            }

            public void SetFade(byte fade)
            {
                if (fade == _fade) return;
                _fade = fade;
                if (_visible) Update(_rect, resize: true);
            }

            public void Place(RECT r)
            {
                if (r.IsEmpty)
                {
                    if (_visible) { ShowWindow(Handle, SW_HIDE); _visible = false; }
                    return;
                }
                bool sameSize = r.Width == _rect.Width && r.Height == _rect.Height;
                if (_visible && sameSize && r.Left == _rect.Left && r.Top == _rect.Top) return;
                Update(r, resize: !_visible || !sameSize);
                _rect = r;
                if (!_visible) { ShowWindow(Handle, SW_SHOWNOACTIVATE); _visible = true; }
            }

            private void Update(RECT r, bool resize)
            {
                var position = new POINT { X = r.Left, Y = r.Top };
                if (!resize)
                {
                    MoveLayeredWindow(Handle, IntPtr.Zero, ref position, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, 0, IntPtr.Zero, 0);
                    return;
                }
                EnsureBitmap(r.Width, r.Height);
                var size = new SIZE { cx = r.Width, cy = r.Height };
                var source = new POINT();
                var blend = new BLENDFUNCTION { BlendOp = 0, SourceConstantAlpha = _fade, AlphaFormat = 1 }; // AC_SRC_OVER, AC_SRC_ALPHA
                UpdateLayeredWindow(Handle, IntPtr.Zero, ref position, ref size, _dc, ref source, 0, ref blend, ULW_ALPHA);
            }

            /// <summary>Grows the color block to at least this size; it never shrinks.</summary>
            private void EnsureBitmap(int width, int height)
            {
                if (width <= _bitmapWidth && height <= _bitmapHeight) return;
                width = Math.Max(width, _bitmapWidth);
                height = Math.Max(height, _bitmapHeight);
                var header = new BITMAPINFOHEADER
                {
                    biSize = Marshal.SizeOf(typeof(BITMAPINFOHEADER)),
                    biWidth = width,
                    biHeight = -height, // top-down
                    biPlanes = 1,
                    biBitCount = 32,
                };
                IntPtr bitmap = CreateDIBSection(_dc, ref header, 0, out IntPtr bits, IntPtr.Zero, 0);
                if (bitmap == IntPtr.Zero) return;
                IntPtr previous = SelectObject(_dc, bitmap);
                if (_bitmap == IntPtr.Zero) _oldBitmap = previous;
                else DeleteObject(_bitmap);
                _bitmap = bitmap;
                _bits = bits;
                _bitmapWidth = width;
                _bitmapHeight = height;
                Fill();
            }

            private void Fill()
            {
                var row = new int[_bitmapWidth];
                for (int i = 0; i < row.Length; i++) row[i] = _pixel;
                for (int y = 0; y < _bitmapHeight; y++)
                    Marshal.Copy(row, 0, _bits + y * _bitmapWidth * 4, row.Length);
            }

            protected override void WndProc(ref Message m)
            {
                if (m.Msg == WM_NCHITTEST)
                {
                    m.Result = (IntPtr)HTTRANSPARENT;
                    return;
                }
                base.WndProc(ref m);
            }

            public void Dispose()
            {
                DestroyHandle();
                if (_dc != IntPtr.Zero)
                {
                    if (_bitmap != IntPtr.Zero) { SelectObject(_dc, _oldBitmap); DeleteObject(_bitmap); }
                    DeleteDC(_dc);
                    _dc = _bitmap = IntPtr.Zero;
                }
            }
        }
    }
}

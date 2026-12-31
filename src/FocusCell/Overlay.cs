using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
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
    /// the column in the fill windows. Two more windows hold the header labels: small rounded tags
    /// with the text that names the row and the column, drawn above the bands. Eight more mark the
    /// pinned cell: lines along its row and column, and a border around it.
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
        public const int Count = 26;

        /// <summary>How many header labels there are: 0 names the row, 1 the column.</summary>
        public const int LabelCount = 2;

        private readonly Band[] _bands = new Band[Count];
        private readonly Label[] _labels = new Label[LabelCount];
        private IntPtr _owner;

        public Overlay()
        {
            for (int i = 0; i < Count; i++) _bands[i] = new Band();
            for (int i = 0; i < LabelCount; i++) _labels[i] = new Label();
        }

        /// <summary>
        /// Sets the text and color of label <paramref name="index"/> (null text: none) and returns
        /// its size in pixels, empty for none. Drawn again only when the text or color changed.
        /// </summary>
        public SIZE SetLabel(int index, string text, int rgb) => _labels[index].SetContent(text, rgb);

        /// <summary>Sets the color and opacity of window <paramref name="index"/>.</summary>
        public void SetColor(int index, int rgb, byte alpha) => _bands[index].SetColor(rgb, alpha);

        /// <summary>Fades window <paramref name="index"/> as a whole: 255 shows it as colored, 0 not at all.</summary>
        public void SetFade(int index, byte fade) => _bands[index].SetFade(fade);

        /// <summary>
        /// Shows one rectangle in screen pixels per window and one per label; empty ones are hidden.
        /// </summary>
        public void Show(IntPtr owner, RECT[] rects, RECT[] labels)
        {
            bool rebuilt = false;
            foreach (var band in _bands) rebuilt |= band.EnsureHandle();
            foreach (var label in _labels) rebuilt |= label.EnsureHandle();
            if (owner != _owner || rebuilt)
            {
                foreach (var band in _bands) SetOwner(band.Handle, owner);
                foreach (var label in _labels) SetOwner(label.Handle, owner);
                _owner = owner;
            }
            for (int i = 0; i < Count; i++) _bands[i].Place(rects[i]);
            for (int i = 0; i < LabelCount; i++) _labels[i].Place(labels[i]);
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
            foreach (var label in _labels) if (label.Visible) visible++;
            for (IntPtr h = GetWindow(_owner, GW_HWNDPREV); h != IntPtr.Zero && IsOurs(h); h = GetWindow(h, GW_HWNDPREV))
                stacked++;
            if (stacked >= visible) return;
            // Each window goes right on top of the owner, under the ones placed before it: the labels
            // first, so they stay above the bands.
            foreach (var label in _labels) if (label.Visible) PutOnOwner(label.Handle);
            foreach (var band in _bands) if (band.Visible) PutOnOwner(band.Handle);
        }

        /// <summary>Puts a window right on top of the owner, below the overlay windows already there.</summary>
        private void PutOnOwner(IntPtr handle)
        {
            IntPtr above = GetWindow(_owner, GW_HWNDPREV);
            if (above == handle) return;
            // Inserting after the window above the owner puts this one right on top of the owner.
            SetWindowPos(handle, above, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
        }

        private bool IsOurs(IntPtr h)
        {
            foreach (var band in _bands) if (band.Handle == h) return true;
            foreach (var label in _labels) if (label.Handle == h) return true;
            return false;
        }

        public void Hide()
        {
            foreach (var band in _bands) band.Place(default);
            foreach (var label in _labels) label.Place(default);
        }

        public void Dispose()
        {
            foreach (var band in _bands) band.Dispose();
            foreach (var label in _labels) label.Dispose();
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

        /// <summary>
        /// A header label: a rounded tag in the band's color with the text in white, or in black on a
        /// light color. Its picture is drawn once per text and color with GDI+ into a premultiplied
        /// 32-bit bitmap and handed to the window as a band's is.
        /// </summary>
        private sealed class Label : NativeWindow, IDisposable
        {
            private static readonly int MaxWidth = Geometry.ScaleForScreen(260);
            private static readonly int PadX = Geometry.ScaleForScreen(8), PadY = Geometry.ScaleForScreen(2);
            private static readonly Font TextFont = new Font("Segoe UI", Geometry.ScaleForScreen(12), FontStyle.Bold, GraphicsUnit.Pixel);
            private const byte Opacity = 240;

            private string _text;
            private int _rgb = -1;
            private RECT _rect;
            private bool _visible, _redrawn;
            private IntPtr _dc, _bitmap, _oldBitmap;
            private int _width, _height;

            public bool Visible => _visible;

            public Label()
            {
                Create();
                _dc = CreateCompatibleDC(IntPtr.Zero);
            }

            private void Create() => CreateHandle(new CreateParams
            {
                Style = WS_POPUP | WS_DISABLED,
                ExStyle = WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW,
            });

            /// <summary>Recreates the window after its owner took it along when closing; true if it did.</summary>
            public bool EnsureHandle()
            {
                if (Handle != IntPtr.Zero) return false;
                Create();
                _visible = false;
                return true;
            }

            public SIZE SetContent(string text, int rgb)
            {
                if (string.IsNullOrEmpty(text)) return default;
                if (text != _text || rgb != _rgb) Draw(text, rgb);
                return new SIZE { cx = _width, cy = _height };
            }

            private void Draw(string text, int rgb)
            {
                using (var format = new StringFormat(StringFormat.GenericTypographic))
                {
                    format.FormatFlags |= StringFormatFlags.NoWrap | StringFormatFlags.MeasureTrailingSpaces;
                    format.Trimming = StringTrimming.EllipsisCharacter;
                    format.LineAlignment = StringAlignment.Center;
                    SizeF measured;
                    using (var probe = new Bitmap(1, 1))
                    using (var g = Graphics.FromImage(probe))
                    {
                        g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                        measured = g.MeasureString(text, TextFont, MaxWidth, format);
                    }
                    int width = Math.Min((int)Math.Ceiling(measured.Width), MaxWidth) + 2 * PadX;
                    int height = TextFont.Height + 2 * PadY;
                    using (var picture = new Bitmap(width, height, PixelFormat.Format32bppPArgb))
                    {
                        using (var g = Graphics.FromImage(picture))
                        using (var path = Rounded(width, height))
                        using (var back = new SolidBrush(Color.FromArgb(Opacity, Color.FromArgb(rgb))))
                        using (var fore = new SolidBrush(Light(rgb) ? Color.FromArgb(32, 32, 32) : Color.White))
                        {
                            g.Clear(Color.Transparent);
                            g.SmoothingMode = SmoothingMode.AntiAlias;
                            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                            g.FillPath(back, path);
                            g.DrawString(text, TextFont, fore, new RectangleF(PadX, 0, width - 2 * PadX, height), format);
                        }
                        Store(picture);
                    }
                }
                _text = text;
                _rgb = rgb;
                _redrawn = true;
            }

            /// <summary>A rectangle with fully rounded ends.</summary>
            private static GraphicsPath Rounded(int width, int height)
            {
                var path = new GraphicsPath();
                int d = height - 1;
                path.AddArc(0, 0, d, d, 90, 180);
                path.AddArc(width - 1 - d, 0, d, d, 270, 180);
                path.CloseFigure();
                return path;
            }

            /// <summary>True for a color light enough that white text would not read on it.</summary>
            private static bool Light(int rgb) =>
                ((rgb >> 16) & 0xFF) * 299 + ((rgb >> 8) & 0xFF) * 587 + (rgb & 0xFF) * 114 > 160000;

            /// <summary>Copies the picture, already premultiplied, into this window's bitmap.</summary>
            private void Store(Bitmap picture)
            {
                int width = picture.Width, height = picture.Height;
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
                BitmapData data = picture.LockBits(new Rectangle(0, 0, width, height), ImageLockMode.ReadOnly, PixelFormat.Format32bppPArgb);
                try
                {
                    var row = new byte[width * 4];
                    for (int y = 0; y < height; y++)
                    {
                        Marshal.Copy(data.Scan0 + y * data.Stride, row, 0, row.Length);
                        Marshal.Copy(row, 0, bits + y * row.Length, row.Length);
                    }
                }
                finally
                {
                    picture.UnlockBits(data);
                }
                IntPtr previous = SelectObject(_dc, bitmap);
                if (_bitmap == IntPtr.Zero) _oldBitmap = previous;
                else DeleteObject(_bitmap);
                _bitmap = bitmap;
                _width = width;
                _height = height;
            }

            public void Place(RECT r)
            {
                if (r.IsEmpty || _bitmap == IntPtr.Zero)
                {
                    if (_visible) { ShowWindow(Handle, SW_HIDE); _visible = false; }
                    return;
                }
                bool sameSize = r.Width == _rect.Width && r.Height == _rect.Height;
                bool moveOnly = _visible && !_redrawn && sameSize;
                if (moveOnly && r.Left == _rect.Left && r.Top == _rect.Top) return;
                var position = new POINT { X = r.Left, Y = r.Top };
                if (moveOnly)
                {
                    MoveLayeredWindow(Handle, IntPtr.Zero, ref position, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, 0, IntPtr.Zero, 0);
                }
                else
                {
                    // A label cut at the edge of the cells shows the part of its picture that fits.
                    var size = new SIZE { cx = Math.Min(r.Width, _width), cy = Math.Min(r.Height, _height) };
                    var source = new POINT();
                    var blend = new BLENDFUNCTION { BlendOp = 0, SourceConstantAlpha = 255, AlphaFormat = 1 }; // AC_SRC_OVER, AC_SRC_ALPHA
                    UpdateLayeredWindow(Handle, IntPtr.Zero, ref position, ref size, _dc, ref source, 0, ref blend, ULW_ALPHA);
                    _redrawn = false;
                }
                _rect = r;
                if (!_visible) { ShowWindow(Handle, SW_SHOWNOACTIVATE); _visible = true; }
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

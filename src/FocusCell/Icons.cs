using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace FocusCell
{
    /// <summary>Ribbon images drawn at run time, so they always show the current color.</summary>
    internal static class Icons
    {
        /// <summary>A small grid with a highlighted row and column.</summary>
        public static object Crosshair(int rgb, byte alpha) => Crosshair(rgb, rgb, alpha);

        /// <summary>A small grid with a highlighted row and column, each in its own color.</summary>
        public static object Crosshair(int rgb, int columnRgb, byte alpha)
        {
            const int size = 32, cells = 4, cell = size / cells;
            using (var bmp = new Bitmap(size, size))
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(System.Drawing.Color.White);
                int a = System.Math.Max((int)alpha, 110);
                using (var rowBrush = new SolidBrush(System.Drawing.Color.FromArgb(a, FromRgb(rgb))))
                using (var columnBrush = new SolidBrush(System.Drawing.Color.FromArgb(a, FromRgb(columnRgb))))
                {
                    g.FillRectangle(rowBrush, 0, cell, size, cell);
                    g.FillRectangle(columnBrush, cell, 0, cell, size);
                }
                using (var white = new SolidBrush(System.Drawing.Color.White))
                    g.FillRectangle(white, cell, cell, cell, cell);
                using (var grid = new Pen(System.Drawing.Color.FromArgb(170, 170, 170)))
                {
                    for (int i = 0; i <= cells; i++)
                    {
                        int p = System.Math.Min(i * cell, size - 1);
                        g.DrawLine(grid, p, 0, p, size);
                        g.DrawLine(grid, 0, p, size, p);
                    }
                }
                using (var border = new Pen(FromRgb(rgb), 2))
                    g.DrawRectangle(border, cell + 1, cell + 1, cell - 2, cell - 2);
                return Picture.From(bmp);
            }
        }

        /// <summary>An arrow pointing left (back) or right (forward).</summary>
        public static object Arrow(bool left)
        {
            const int size = 32;
            using (var bmp = new Bitmap(size, size))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(System.Drawing.Color.Transparent);
                var points = new[] { new PointF(4, 16), new PointF(16, 4), new PointF(16, 11), new PointF(28, 11),
                    new PointF(28, 21), new PointF(16, 21), new PointF(16, 28) };
                if (!left) for (int i = 0; i < points.Length; i++) points[i].X = size - points[i].X;
                using (var brush = new SolidBrush(System.Drawing.Color.FromArgb(0x10, 0x7C, 0x41)))
                    g.FillPolygon(brush, points);
                return Picture.From(bmp);
            }
        }

        /// <summary>A plain color square with a thin border.</summary>
        public static object Swatch(int rgb, int size = 16)
        {
            using (var bmp = new Bitmap(size, size))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.None;
                using (var brush = new SolidBrush(FromRgb(rgb)))
                    g.FillRectangle(brush, 0, 0, size, size);
                using (var pen = new Pen(System.Drawing.Color.FromArgb(120, 120, 120)))
                    g.DrawRectangle(pen, 0, 0, size - 1, size - 1);
                return Picture.From(bmp);
            }
        }

        private static System.Drawing.Color FromRgb(int rgb) =>
            System.Drawing.Color.FromArgb((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);

        /// <summary>Office ribbon callbacks take IPictureDisp; AxHost exposes the converter.</summary>
        private sealed class Picture : AxHost
        {
            private Picture() : base(string.Empty) { }
            public static object From(Image image) => GetIPictureDispFromPicture(image);
        }
    }
}

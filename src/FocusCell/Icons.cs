using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace FocusCell
{
    /// <summary>Ribbon images drawn at run time, so they always show the current color.</summary>
    internal static class Icons
    {
        /// <summary>A small grid with a highlighted row and column.</summary>
        public static object Crosshair(int rgb, byte alpha)
        {
            const int size = 32, cells = 4, cell = size / cells;
            using (var bmp = new Bitmap(size, size))
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(System.Drawing.Color.White);
                var tint = System.Drawing.Color.FromArgb(System.Math.Max((int)alpha, 110), FromRgb(rgb));
                using (var brush = new SolidBrush(tint))
                {
                    g.FillRectangle(brush, 0, cell, size, cell);
                    g.FillRectangle(brush, cell, 0, cell, size);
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

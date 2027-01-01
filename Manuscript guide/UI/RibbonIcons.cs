using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace Manuscript_guide.UI
{
    // The large commands have a 32-unit grid. Compact commands are drawn
    // separately on a 16-unit grid, even at 200% or when reused on a pane.
    internal static partial class RibbonIcons
    {
        private static readonly Color Ink = Color.FromArgb(57, 83, 118);
        private static readonly Color Blue = Color.FromArgb(22, 112, 213);
        private static readonly Color Sky = Color.FromArgb(59, 177, 254);
        private static readonly Color Teal = Color.FromArgb(0, 142, 129);
        private static readonly Color Mint = Color.FromArgb(33, 197, 185);
        private static readonly Color Wash = Color.FromArgb(43, 70, 170, 254);
        private static readonly Color Foam = Color.FromArgb(45, 30, 210, 179);
        private static readonly Color Stop = Color.FromArgb(211, 66, 82);

        internal static int PixelSize(bool large, int dpi)
        {
            if (dpi < 96 || dpi > 480) dpi = 96;
            return ((large ? 32 : 16) * dpi + 48) / 96;
        }

        internal static Bitmap Create(string name, int size)
        {
            if (size < 1 || size > 512) throw new ArgumentOutOfRangeException(nameof(size));
            // Average premultiplied pixels so smooth edges retain their colour on
            // both light and dark surfaces. Never upscale a smaller raster.
            const int samples = 4;
            using (var source = new Bitmap(size * samples, size * samples, PixelFormat.Format32bppPArgb))
            {
                using (var g = Graphics.FromImage(source))
                {
                    g.Clear(Color.Transparent);
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    var canvas = new Canvas(g);
                    g.ScaleTransform(source.Width / 32f, source.Height / 32f);
                    if (!canvas.Large(name))
                    {
                        g.ScaleTransform(2, 2);
                        canvas.Small(name);
                    }
                }
                return Resolve(source, size, samples);
            }
        }

        private static Bitmap Resolve(Bitmap source, int size, int samples)
        {
            var pixels = new byte[source.Width * source.Height * 4];
            var bits = source.LockBits(new Rectangle(0, 0, source.Width, source.Height),
                ImageLockMode.ReadOnly, source.PixelFormat);
            try { Marshal.Copy(bits.Scan0, pixels, 0, pixels.Length); }
            finally { source.UnlockBits(bits); }
            var image = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            try
            {
                int area = samples * samples;
                for (int y = 0; y < size; y++)
                for (int x = 0; x < size; x++)
                {
                    int a = 0, r = 0, g = 0, b = 0;
                    for (int j = 0; j < samples; j++)
                    {
                        int i = ((y * samples + j) * source.Width + x * samples) * 4;
                        for (int k = 0; k < samples; k++)
                        {
                            b += pixels[i++]; g += pixels[i++]; r += pixels[i++]; a += pixels[i++];
                        }
                    }
                    int alpha = (a + area / 2) / area;
                    if (alpha == 0) continue;
                    int Straight(int c) => Math.Min(255, (c * 255 + a / 2) / a);
                    image.SetPixel(x, y, Color.FromArgb(alpha, Straight(r), Straight(g), Straight(b)));
                }
                return image;
            }
            catch { image.Dispose(); throw; }
        }

        private sealed partial class Canvas
        {
            private readonly Graphics g;
            internal Canvas(Graphics graphics) { g = graphics; }

            internal bool Large(string name)
            {
                switch (name)
                {
                    case "btnDetectAll":
                        // Leave the document outline open behind the inspection lens.
                        using (var page = new GraphicsPath())
                        {
                            page.AddLine(12, 28, 6, 28);
                            page.AddArc(3, 22, 6, 6, 90, 90);
                            page.AddArc(3, 3, 6, 6, 180, 90);
                            page.AddLines(new[] { new PointF(17, 3), new PointF(24, 10), new PointF(24, 12) });
                            Paint(page, Color.Empty, Ink, 1.85f);
                        }
                        Fold(17, 3, 7);
                        Line(Blue, 2, 8, 12, 14, 12);
                        Line(Blue, 2, 8, 17, 11, 17);
                        Lens(20, 20.5f, 6.25f, 29, 2.25f);
                        return true;
                    case "btnReview":
                        Box(Color.Empty, Blue, 1.9f, 3, 4, 26, 24, 3.5f);
                        Box(Foam, Color.Empty, 0, 18, 5, 10, 22, 2);
                        Line(Blue, 1.8f, 17, 5, 17, 27);
                        Line(Ink, 2, 7.5f, 11, 12.5f, 11);
                        Line(Ink, 2, 7.5f, 16, 12.5f, 16);
                        Line(Ink, 2, 7.5f, 21, 10.5f, 21);
                        Line(Teal, 2, 20, 13, 22, 15, 26, 10.5f);
                        Line(Teal, 2, 20.5f, 21, 25.5f, 21);
                        return true;
                    case "btnPunc":
                        Quote(5, Sky, Blue);
                        Quote(18, Mint, Teal);
                        Line(Ink, 1.9f, 4, 23, 4, 27, 28, 27, 28, 23);
                        Circle(Teal, Color.Empty, 0, 16, 23, 1.4f);
                        return true;
                    case "btnScience":
                        // A typeset sum with an open lower right corner for the check.
                        Line(Ink, 2, 23, 9, 23, 4, 4, 4);
                        Line(Blue, 2.45f, 4, 4, 14, 15.5f, 4, 27);
                        Line(Ink, 2, 4, 27, 13, 27);
                        Circle(Foam, Color.Empty, 0, 23, 22, 7.5f);
                        Line(Teal, 2.4f, 18, 22, 21.5f, 25.5f, 28, 18.5f);
                        return true;
                    case "btnStatistics":
                        Line(Ink, 2, 3, 4, 3, 28, 29, 28);
                        Box(Blue, Color.Empty, 0, 7, 16, 5, 9, 1.4f);
                        Box(Teal, Color.Empty, 0, 15, 5, 5, 20, 1.4f);
                        Box(Sky, Color.Empty, 0, 23, 10, 5, 15, 1.4f);
                        return true;
                    case "btnFigures":
                        Box(Wash, Ink, 1.9f, 3, 3, 26, 19, 3);
                        Circle(Teal, Color.Empty, 0, 10, 9, 2.25f);
                        Line(Blue, 2, 4, 19, 11, 13, 16, 17, 22, 10, 28, 16);
                        Line(Teal, 2.25f, 4, 27, 9, 27);
                        Line(Ink, 2, 14, 27, 27, 27);
                        return true;
                    case "btnKeyword":
                        Lens(13.5f, 13.5f, 10.5f, 28.6f, 2.15f);
                        Line(Ink, 2, 8.5f, 11, 18.5f, 11);
                        Line(Teal, 2, 8.5f, 16, 15, 16);
                        return true;
                    case "btnFixVisible":
                        Box(Foam, Ink, 1.85f, 4, 3, 24, 26, 3.5f);
                        for (int y = 11; y <= 21; y += 10)
                        {
                            Line(Teal, 2.3f, 8, y, 10.5f, y + 2.5f, 15, y - 2.5f);
                            Line(Ink, 2, 19.5f, y, 24, y);
                        }
                        return true;
                    case "btnSettings":
                        for (int y = 7; y <= 25; y += 9)
                        {
                            int x = y == 16 ? 22 : 10;
                            Line(Ink, 1.8f, 3, y, x - 4, y);
                            Line(Ink, 1.8f, x + 4, y, 29, y);
                            Circle(y == 16 ? Foam : Wash, y == 16 ? Teal : Blue, 2, x, y, 3.9f);
                        }
                        return true;
                    default: return false;
                }
            }

        }
    }
}

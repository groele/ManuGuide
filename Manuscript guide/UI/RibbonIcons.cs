using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace Manuscript_guide.UI
{
    /// <summary>Small Office commands use heavier strokes on the same 32-unit grid.</summary>
    internal static class RibbonIcons
    {
        private static readonly Color Ink = Color.FromArgb(42, 68, 96);
        private static readonly Color Blue = Color.FromArgb(26, 103, 184);
        private static readonly Color Teal = Color.FromArgb(0, 128, 123);
        private static readonly Color Ice = Color.FromArgb(224, 240, 255);
        private static readonly Color Mint = Color.FromArgb(218, 246, 241);
        private static readonly Color Paper = Color.FromArgb(252, 254, 255);
        private static readonly Color Amber = Color.FromArgb(202, 99, 24);
        private static readonly Color Gold = Color.FromArgb(255, 213, 112);
        private static readonly Color Stop = Color.FromArgb(189, 66, 48);

        // The ribbon owns the returned image. All drawing resources are local
        // to this call, including in the event of a GDI+ failure.
        internal static Bitmap Create(string name, int size)
        {
            if (size <= 0) throw new ArgumentOutOfRangeException(nameof(size));
            var image = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            try
            {
                using (Graphics g = Graphics.FromImage(image))
                {
                    g.Clear(Color.Transparent);
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    g.ScaleTransform(size / 32f, size / 32f);
                    new Canvas(g, size <= 20).Draw(name);
                }
                return image;
            }
            catch
            {
                image.Dispose();
                throw;
            }
        }

        private sealed class Canvas
        {
            private readonly Graphics g;
            private readonly float stroke;
            private readonly bool small;

            internal Canvas(Graphics graphics, bool compact)
            {
                g = graphics;
                small = compact;
                stroke = compact ? 3f : 2.15f;
            }

            internal void Draw(string name)
            {
                switch (name)
                {
                    case "btnDetectAll":
                        Page();
                        Line(Blue, stroke, 9, 11, 16, 11);
                        Line(Blue, stroke, 9, 16, 12, 16);
                        Line(Ink, 4, 25, 25, 29, 29);
                        Circle(Mint, Teal, 2.6f, 20, 20, 7.5f);
                        Line(Teal, 2.3f, 16.5f, 20, 19, 22.5f, 23.5f, 17.5f);
                        break;
                    case "btnReview":
                        Box(Paper, Ink, stroke, 2.5f, 4, 27, 24, 3);
                        Box(Ice, Color.Empty, 0, 18, 5.5f, 10, 21, 1.5f);
                        Line(Ink, stroke, 17, 5, 17, 27);
                        Line(Blue, stroke, 6.5f, 10, 13, 10);
                        Line(Blue, stroke, 6.5f, 15, 12, 15);
                        Line(Blue, stroke, 6.5f, 20, 10, 20);
                        Box(Teal, Color.Empty, 0, 20, 8, 7, 7, 2);
                        Line(Blue, stroke, 21, 19, 26, 19);
                        Line(Blue, stroke, 21, 23, 24, 23);
                        break;
                    case "btnFormatting":
                        Line(Blue, stroke, 4, 11, 4, 5, 20, 5, 20, 11);
                        Line(Blue, stroke, 12, 5, 12, 25);
                        Line(Blue, stroke, 6, 25, 18, 25);
                        Line(Teal, stroke, 22, 16, 26, 12, 30, 16);
                        Line(Teal, stroke, 26, 13, 26, 27);
                        Line(Teal, stroke, 22, 24, 26, 28, 30, 24);
                        break;
                    case "btnCleanup":
                        Line(Ink, stroke, 4, 7, 4, 25);
                        Line(Ink, stroke, 28, 7, 28, 25);
                        Line(Blue, stroke, 9, 16, 23, 16);
                        Line(Blue, stroke, 13, 11, 8, 16, 13, 21);
                        Line(Blue, stroke, 19, 11, 24, 16, 19, 21);
                        break;
                    case "btnConsistency":
                        Box(Paper, Ink, stroke, 3, 4, 24, 20, 2);
                        Circle(Blue, Color.Empty, 0, 10, 10, 2.4f);
                        Line(Blue, stroke, 5, 21, 15, 12, 20, 16);
                        Circle(Mint, Teal, stroke, 23, 22, 8);
                        Line(Teal, stroke, 19, 22, 22, 25, 27, 19);
                        break;
                    case "btnPunc":
                        // Draw both commas as paths, independent of installed fonts.
                        Comma(5, Blue);
                        Comma(17, Teal);
                        Line(Ink, stroke, 5, 23, 5, 27, 27, 27, 27, 23);
                        break;
                    case "btnCap":
                        if (small)
                        {
                            // A single-storey lowercase a retains an open counter at 16 px.
                            Line(Blue, 3.6f, 2.5f, 25, 9, 6, 15.5f, 25);
                            Line(Blue, 3, 5, 19, 13, 19);
                            Circle(Color.Empty, Teal, 3.3f, 23.5f, 19.5f, 5);
                            Line(Teal, 3.4f, 28.5f, 14, 28.5f, 25);
                            break;
                        }
                        Line(Blue, 3.2f, 2.5f, 25, 9.5f, 6, 16.5f, 25);
                        Line(Blue, 2.8f, 5.5f, 18, 13.5f, 18);
                        using (var p = new GraphicsPath())
                        {
                            p.AddBezier(19, 14, 21, 10.5f, 28.5f, 10.5f, 28.5f, 16.5f);
                            p.AddLine(28.5f, 16.5f, 28.5f, 25);
                            p.StartFigure();
                            p.AddBezier(28.5f, 17.5f, 23, 17.5f, 19, 18, 19, 22);
                            p.AddBezier(19, 22, 19, 26.5f, 26.5f, 26, 28.5f, 21.5f);
                            Paint(p, Color.Empty, Teal, 2.8f);
                        }
                        break;
                    case "btnDash":
                        if (small)
                        {
                            Line(Blue, 4, 12, 6, 20, 6);
                            Line(Blue, 4, 8, 15, 24, 15);
                            Line(Teal, 3.5f, 4, 24, 28, 24);
                            Line(Teal, 3, 4, 21, 4, 27);
                            Line(Teal, 3, 28, 21, 28, 27);
                            break;
                        }
                        Line(Ink, 2.8f, 4, 6, 11, 6);
                        Line(Blue, 2.8f, 4, 13, 20, 13);
                        Line(Teal, 2.8f, 4, 20, 28, 20);
                        Line(Ink, 2, 4, 25, 4, 28);
                        Line(Ink, 2, 28, 25, 28, 28);
                        Line(Ink, 2, 4, 26.5f, 28, 26.5f);
                        break;
                    case "btnWord":
                        if (small)
                        {
                            Polygon(Ice, Blue, 3, 3, 5, 29, 5, 29, 22, 16, 22, 8, 28, 8, 22, 3, 22);
                            for (int i = 0; i < 3; i++)
                                Circle(Teal, Color.Empty, 0, 9 + i * 7, 13.5f, 2.2f);
                            break;
                        }
                        Polygon(Paper, Ink, stroke, 3, 5, 29, 5, 29, 23, 15, 23, 8, 29, 8, 23, 3, 23);
                        Line(Blue, 2.5f, 8, 11, 23, 11);
                        Line(Teal, 2.4f, 8, 18, 11, 15.5f, 14, 18, 17, 15.5f, 20, 18, 23, 15.5f);
                        break;
                    case "btnData":
                        Line(Blue, 2.8f, 7, 8, 11, 5, 11, 16);
                        Line(Blue, 2.5f, 7.5f, 16, 14, 16);
                        Two(17.5f, 5, 2.6f);
                        Box(Ice, Ink, 2, 2.5f, 20, 27, 8.5f, 1.5f);
                        for (int i = 0; i < 5; i++)
                            Line(Ink, 1.8f, 6 + i * 5, 20.5f, 6 + i * 5, i % 2 == 0 ? 24.5f : 23);
                        break;
                    case "btnItal":
                        Polygon(Blue, Color.Empty, 0, 13, 4, 27, 4, 26, 7, 21.5f, 7,
                            14.5f, 24, 19, 24, 18, 27, 4, 27, 5, 24, 9.5f, 24, 16.5f, 7, 12, 7);
                        Line(Teal, 2.8f, 21, 25, 24, 28, 30, 20);
                        break;
                    case "btnSub":
                        Line(Blue, 3.4f, 4, 6, 17, 23);
                        Line(Blue, 3.4f, 17, 6, 4, 23);
                        Two(20, 17, 2.7f);
                        break;
                    case "btnKeyword":
                        Line(Teal, 3.5f, 4, 28, 25, 28);
                        Polygon(Teal, Ink, 2, 5, 24, 8, 17, 21.5f, 3.5f, 29, 11, 15.5f, 24);
                        Polygon(Mint, Ink, 2, 5, 24, 8, 17, 15.5f, 24);
                        Line(Paper, 2.2f, 11.5f, 14, 18.5f, 21);
                        break;
                    case "btnFixVisible":
                        Box(Paper, Ink, stroke, 3, 3, 21, 26, 2.5f);
                        Line(Teal, 2.4f, 6.5f, 10, 8.5f, 12, 12, 8);
                        Line(Blue, stroke, 15.5f, 10, 20, 10);
                        Line(Teal, 2.4f, 6.5f, 18, 8.5f, 20, 12, 16);
                        Polygon(Gold, Amber, 2, 15.5f, 28.5f, 17, 23, 26, 14, 30, 18, 21, 27);
                        Line(Amber, 2, 23.5f, 16.5f, 27.5f, 20.5f);
                        break;
                    case "btnSettings":
                        for (int i = 0; i < 3; i++)
                        {
                            int y = 6 + i * 10;
                            Line(Ink, 2.5f, 3, y, 29, y);
                            Circle(Paper, i == 1 ? Teal : Blue, 2.7f, i == 1 ? 22 : 10, y, 3.7f);
                        }
                        break;
                    default:
                        DrawSmallCommand(name);
                        break;
                }
            }

            private void DrawSmallCommand(string name)
            {
                const float bold = 3.5f;
                switch (name)
                {
                    case "btnRescan":
                        using (var p = new GraphicsPath())
                        {
                            p.AddArc(5, 5, 22, 22, 6, 298);
                            Paint(p, Color.Empty, Blue, bold);
                        }
                        Polygon(Blue, Color.Empty, 0, 26, 2, 26, 13, 15, 12);
                        break;
                    case "btnRestoreIgnored":
                        using (var p = new GraphicsPath())
                        {
                            p.AddLine(4, 11, 19, 11);
                            p.AddBezier(19, 11, 30, 11, 30, 26, 19, 26);
                            p.AddLine(19, 26, 11, 26);
                            Paint(p, Color.Empty, Blue, 4);
                        }
                        Line(Blue, 4, 11, 4, 4, 11, 11, 18);
                        break;
                    case "btnExportSettings":
                        // Repeat the settings sliders on the page, with a download arrow.
                        Line(Blue, 3, 15, 28, 4, 28, 4, 4, 24, 4, 24, 9);
                        Line(Blue, 2.6f, 8, 11, 18, 11);
                        Circle(Blue, Color.Empty, 0, 11, 11, 3);
                        Line(Blue, 2.6f, 8, 19, 16, 19);
                        Circle(Blue, Color.Empty, 0, 14, 19, 3);
                        Line(Teal, bold, 24, 14, 24, 28);
                        Line(Teal, bold, 19, 23, 24, 28, 29, 23);
                        break;
                    case "btnExport":
                        Line(Ink, stroke, 14, 5, 5, 5, 5, 27, 23, 27, 23, 20);
                        Line(Teal, bold, 14, 18, 27, 5);
                        Line(Teal, bold, 17, 5, 27, 5, 27, 15);
                        break;
                    case "btnCancel":
                        Box(Stop, Color.Empty, 0, 3, 3, 26, 26, 6);
                        Box(Paper, Color.Empty, 0, 10, 10, 12, 12, 1.5f);
                        break;
                    case "btnPrevious":
                    case "btnNext":
                        bool up = name == "btnPrevious";
                        int tip = up ? 5 : 27;
                        int side = up ? 15 : 17;
                        Line(Blue, 4, 6, side, 16, tip, 26, side);
                        Line(Blue, 4, 16, tip, 16, 32 - tip);
                        break;
                    case "btnAutoOnly":
                        Polygon(Ice, Ink, stroke, 3, 5, 29, 5, 19, 16, 19, 20, 12, 26, 12, 16);
                        Line(Teal, 4, 17, 24, 21, 28, 29, 18);
                        break;
                    case "btnFixAll":
                        // A second check distinguishes the document-wide action.
                        Line(Amber, 4, 3, 14, 10, 21, 23, 6);
                        Line(Amber, 4, 12, 24, 16, 28, 29, 13);
                        break;
                    case "btnBackup":
                        Polygon(Ice, Ink, stroke, 4, 4, 22, 4, 28, 10, 28, 27, 4, 27);
                        Box(Blue, Color.Empty, 0, 9, 4, 11, 8, 1);
                        Line(Teal, 3.8f, 16, 16, 16, 24);
                        Line(Teal, 3.8f, 12, 20, 20, 20);
                        break;
                    case "btnBackups":
                        Polygon(Ice, Blue, stroke, 3, 26, 3, 6, 12, 6, 16, 10, 27, 10, 27, 26);
                        Polygon(Mint, Teal, stroke, 3, 26, 7, 14, 29, 14, 25, 26);
                        break;
                    case "btnClear":
                        Polygon(Paper, Ink, stroke, 3, 19, 18, 4, 28, 14, 15, 27, 11, 27);
                        Polygon(Mint, Teal, 2.6f, 11, 11, 18, 4, 28, 14, 21, 21);
                        Line(Ink, stroke, 12, 27, 29, 27);
                        break;
                    default:
                        Page();
                        Line(Blue, stroke, 10, 14, 19, 14);
                        Line(Blue, stroke, 10, 20, 16, 20);
                        break;
                }
            }

            private void Page()
            {
                Polygon(Paper, Ink, stroke, 5, 3, 18, 3, 25, 10, 25, 28, 5, 28);
                Line(Ink, stroke, 18, 3, 18, 10, 25, 10);
            }

            private void Comma(float x, Color color)
            {
                using (var p = new GraphicsPath())
                {
                    p.AddBezier(x + 2, 20, x + 5, 17, x + 5, 14, x + 5, 13);
                    p.AddBezier(x + 5, 13, x - 2, 14, x - 1, 4, x + 4.5f, 4);
                    p.AddBezier(x + 4.5f, 4, x + 13, 4, x + 10, 17, x + 3, 21);
                    p.CloseFigure();
                    Paint(p, color, Color.Empty, 0);
                }
            }

            private void Two(float x, float y, float width)
            {
                using (var p = new GraphicsPath())
                {
                    p.AddBezier(x, y + 3.5f, x, y - 1.5f, x + 8.5f, y - 1.5f, x + 8.5f, y + 3);
                    p.AddBezier(x + 8.5f, y + 3, x + 8.5f, y + 6.5f, x + 3, y + 8, x, y + 11);
                    p.AddLine(x, y + 11, x + 9, y + 11);
                    Paint(p, Color.Empty, Teal, width);
                }
            }

            private void Circle(Color fill, Color edge, float width, float x, float y, float radius)
            {
                using (var p = new GraphicsPath())
                {
                    p.AddEllipse(x - radius, y - radius, 2 * radius, 2 * radius);
                    Paint(p, fill, edge, width);
                }
            }

            private void Box(Color fill, Color edge, float width, float x, float y, float w, float h, float radius)
            {
                float d = radius * 2;
                using (var p = new GraphicsPath())
                {
                    p.AddArc(x, y, d, d, 180, 90);
                    p.AddArc(x + w - d, y, d, d, 270, 90);
                    p.AddArc(x + w - d, y + h - d, d, d, 0, 90);
                    p.AddArc(x, y + h - d, d, d, 90, 90);
                    p.CloseFigure();
                    Paint(p, fill, edge, width);
                }
            }

            private void Line(Color color, float width, params float[] xy) =>
                Polyline(Color.Empty, color, width, false, xy);

            private void Polygon(Color fill, Color edge, float width, params float[] xy) =>
                Polyline(fill, edge, width, true, xy);

            private void Polyline(Color fill, Color edge, float width, bool close, float[] xy)
            {
                var points = new PointF[xy.Length / 2];
                for (int i = 0; i < points.Length; i++)
                    points[i] = new PointF(xy[2 * i], xy[2 * i + 1]);
                using (var p = new GraphicsPath())
                {
                    p.AddLines(points);
                    if (close) p.CloseFigure();
                    Paint(p, fill, edge, width);
                }
            }

            private void Paint(GraphicsPath path, Color fill, Color edge, float width)
            {
                if (!fill.IsEmpty)
                {
                    using (var brush = new SolidBrush(fill)) g.FillPath(brush, path);
                }
                if (edge.IsEmpty || width <= 0) return;
                if (small) width = Math.Max(2.4f, width);
                using (var pen = new Pen(edge, width)
                {
                    LineJoin = LineJoin.Round,
                    StartCap = LineCap.Round,
                    EndCap = LineCap.Round
                })
                {
                    g.DrawPath(pen, path);
                }
            }
        }
    }
}

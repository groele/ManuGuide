using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace Manuscript_guide.UI
{
    /// <summary>Small Office commands use heavier strokes on the same 32-unit grid.</summary>
    internal static class RibbonIcons
    {
        // Slate outlines and one Office-blue accent, with red reserved for Stop.
        private static readonly Color Ink = Color.FromArgb(64, 82, 103);
        private static readonly Color Blue = Color.FromArgb(21, 99, 185);
        private static readonly Color Stop = Color.FromArgb(196, 49, 58);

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

            internal Canvas(Graphics graphics, bool compact)
            {
                g = graphics;
                stroke = compact ? 3.2f : 2.25f;
            }

            // Use transparent counters so the same shapes can be tinted in the task pane.
            // Keep a clear pixel around the 16 px commands, including their round caps.
            internal void Draw(string name)
            {
                switch (name)
                {
                    case "btnDetectAll":
                        Line(Ink, stroke, 12, 28, 5, 28, 5, 3, 18, 3, 24, 9, 24, 11);
                        Line(Ink, stroke, 18, 4, 18, 9, 23, 9);
                        Line(Ink, stroke, 9, 11, 13, 11);
                        Line(Ink, stroke, 9, 16, 11, 16);
                        Lens(20, 6.5f);
                        break;
                    case "btnReview":
                        Box(Color.Empty, Ink, stroke, 3, 4, 26, 24, 3);
                        Line(Ink, stroke, 17, 5, 17, 27);
                        for (int y = 11; y <= 21; y += 5)
                        {
                            Line(Ink, stroke, 7, y, y == 21 ? 10 : 13, y);
                            Line(Blue, stroke, 21, y, 25, y);
                        }
                        break;
                    case "btnFormatting":
                        Line(Ink, stroke, 4, 10, 4, 6, 19, 6, 19, 10);
                        Line(Ink, stroke, 11, 6, 11, 26);
                        Line(Ink, stroke, 6, 26, 16, 26);
                        Line(Blue, stroke, 20, 17, 24, 13, 28, 17);
                        Line(Blue, stroke, 24, 14, 24, 27);
                        Line(Blue, stroke, 20, 23, 24, 27, 28, 23);
                        break;
                    case "btnCleanup":
                        // Word marks a space with a centered dot.
                        Circle(Blue, Color.Empty, 0, 16, 12, 3);
                        Line(Ink, stroke, 4, 16, 4, 23, 28, 23, 28, 16);
                        break;
                    case "btnConsistency":
                        Line(Ink, stroke, 13, 25, 4, 25, 4, 5, 26, 5, 26, 12);
                        Circle(Blue, Color.Empty, 0, 10, 11, 2.4f);
                        Line(Blue, stroke, 5, 22, 15, 13, 19, 16);
                        Line(Blue, stroke, 16, 23, 20, 27, 28, 18);
                        break;
                    case "btnPunc":
                        for (int x = 10; x <= 22; x += 12)
                        {
                            Box(Blue, Color.Empty, 0, x - 4, 5, 9, 9, 3);
                            using (var p = new GraphicsPath())
                            {
                                p.AddBezier(x + 3.5f, 11, x + 3.5f, 15, x + 2, 18, x - 2, 20);
                                Paint(p, Color.Empty, Blue, stroke);
                            }
                        }
                        Line(Ink, stroke, 5, 23, 5, 27, 27, 27, 27, 23);
                        break;
                    case "btnCap":
                        Line(Ink, stroke, 4, 25, 10, 6, 16, 25);
                        Line(Ink, stroke, 6, 19, 14, 19);
                        Circle(Color.Empty, Blue, stroke, 23.5f, 20, 4.5f);
                        Line(Blue, stroke, 28, 15, 28, 25);
                        break;
                    case "btnDash":
                        Line(Ink, stroke, 4, 7, 12, 7);
                        Line(Ink, stroke, 4, 15, 20, 15);
                        Line(Blue, stroke, 4, 24, 28, 24);
                        Line(Blue, stroke, 4, 21, 4, 27);
                        Line(Blue, stroke, 28, 21, 28, 27);
                        break;
                    case "btnWord":
                        Polygon(Color.Empty, Ink, stroke, 4, 5, 28, 5, 28, 22, 16, 22, 9, 27, 9, 22, 4, 22);
                        Line(Blue, stroke, 10, 13, 14, 17, 22, 10);
                        break;
                    case "btnData":
                        Box(Color.Empty, Ink, stroke, 4, 8, 24, 16, 2);
                        for (int x = 10; x <= 22; x += 6)
                            Line(Blue, stroke, x, 10, x, x == 16 ? 18 : 14);
                        break;
                    case "btnItal":
                        Line(Ink, stroke, 13, 5, 26, 5);
                        Line(Blue, stroke + 1, 20, 6, 12, 26);
                        Line(Ink, stroke, 6, 27, 19, 27);
                        break;
                    case "btnSub":
                        Line(Ink, stroke, 4, 6, 16, 22);
                        Line(Ink, stroke, 16, 6, 4, 22);
                        using (var p = new GraphicsPath())
                        {
                            p.AddBezier(20, 20, 20, 15, 28, 15, 28, 20);
                            p.AddBezier(28, 20, 28, 23, 22, 24, 20, 27);
                            p.AddLine(20, 27, 28, 27);
                            Paint(p, Color.Empty, Blue, stroke);
                        }
                        break;
                    case "btnKeyword":
                        Lens(13.5f, 10);
                        Line(Ink, stroke, 8.5f, 11, 18.5f, 11);
                        Line(Ink, stroke, 8.5f, 16, 15, 16);
                        break;
                    case "btnFixVisible":
                        Box(Color.Empty, Ink, stroke, 4, 3, 24, 26, 3);
                        for (int y = 11; y <= 21; y += 10)
                        {
                            Line(Blue, stroke, 8, y, 10, y + 2, 15, y - 3);
                            Line(Ink, stroke, 19, y, 24, y);
                        }
                        break;
                    case "btnSettings":
                        for (int y = 7; y <= 25; y += 9)
                        {
                            int x = y == 16 ? 22 : 10;
                            Line(Ink, stroke, 3, y, x - 4, y);
                            Line(Ink, stroke, x + 4, y, 29, y);
                            Circle(Color.Empty, Blue, stroke, x, y, 4);
                        }
                        break;
                    default:
                        DrawSmallCommand(name);
                        break;
                }
            }

            private void DrawSmallCommand(string name)
            {
                switch (name)
                {
                    case "btnRescan":
                        using (var p = new GraphicsPath())
                        {
                            p.AddArc(5, 5, 22, 22, 2, 306);
                            Paint(p, Color.Empty, Blue, stroke);
                        }
                        Line(Blue, stroke, 25, 4, 25, 11, 18, 11);
                        break;
                    case "btnPrevious":
                    case "btnNext":
                        int direction = name == "btnPrevious" ? -1 : 1;
                        int tip = 16 + direction * 11;
                        Line(Ink, stroke, 16, 16 - direction * 11, 16, tip);
                        Line(Blue, stroke, 6, 16 + direction, 16, tip, 26, 16 + direction);
                        break;
                    case "btnRestoreIgnored":
                        using (var p = new GraphicsPath())
                        {
                            p.AddLine(5, 11, 20, 11);
                            p.AddBezier(20, 11, 30, 11, 30, 26, 20, 26);
                            p.AddLine(20, 26, 10, 26);
                            Paint(p, Color.Empty, Ink, stroke);
                        }
                        Line(Blue, stroke, 11, 4, 4, 11, 11, 18);
                        break;
                    case "btnExportSettings":
                        Line(Ink, stroke, 15, 27, 4, 27, 4, 5, 22, 5, 22, 10);
                        Line(Blue, stroke, 9, 12, 16, 12);
                        Line(Blue, stroke, 9, 19, 14, 19);
                        Line(Blue, stroke, 23, 15, 23, 27);
                        Line(Blue, stroke, 18, 22, 23, 27, 28, 22);
                        break;
                    case "btnExport":
                        Line(Ink, stroke, 14, 5, 5, 5, 5, 27, 26, 27, 26, 19);
                        Line(Blue, stroke, 13, 19, 27, 5);
                        Line(Blue, stroke, 18, 5, 27, 5, 27, 14);
                        break;
                    case "btnCancel":
                        Box(Stop, Color.Empty, 0, 6, 6, 20, 20, 3);
                        break;
                    case "btnAutoOnly":
                        Line(Ink, stroke, 19, 14, 27, 5, 4, 5, 11, 14, 11, 26);
                        Line(Blue, stroke, 16, 22, 20, 26, 28, 17);
                        break;
                    case "btnFixAll":
                        Line(Ink, stroke, 4, 14, 10, 20, 22, 6);
                        Line(Blue, stroke, 12, 23, 16, 27, 28, 13);
                        break;
                    case "btnClear":
                        Polygon(Color.Empty, Ink, stroke, 4, 20, 18, 5, 27, 14, 15, 27, 11, 27);
                        Line(Blue, stroke, 11, 13, 20, 22);
                        Line(Blue, stroke, 21, 27, 28, 27);
                        break;
                    case "btnBackup":
                        Polygon(Color.Empty, Ink, stroke, 5, 5, 21, 5, 27, 11, 27, 27, 5, 27);
                        Line(Ink, stroke, 11, 6, 11, 12, 19, 12, 19, 6);
                        Line(Blue, stroke, 11, 26, 11, 19, 21, 19, 21, 26);
                        break;
                    case "btnBackups":
                        Line(Ink, stroke, 4, 25, 4, 6, 13, 6, 17, 10, 26, 10, 26, 14);
                        Polygon(Color.Empty, Blue, stroke, 4, 26, 8, 15, 28, 15, 24, 26);
                        break;
                    default:
                        throw new ArgumentException("Unknown ribbon command: " + name, nameof(name));
                }
            }

            private void Lens(float center, float radius)
            {
                float edge = center + radius * 0.7071f;
                Line(Blue, stroke + 1, edge, edge, 29, 29);
                Circle(Color.Empty, Blue, stroke, center, center, radius);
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

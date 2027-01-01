using System;
using System.Drawing;
using System.Drawing.Drawing2D;


namespace Manuscript_guide.UI
{
    internal static partial class RibbonIcons
    {
        private sealed partial class Canvas
        {
            internal void Small(string name)
            {
                const float pen = 1.35f;
                switch (name)
                {
                    case "btnSelectionStats":
                        Line(Blue, pen, 5, 2, 2, 2, 2, 5);
                        Line(Blue, pen, 11, 2, 14, 2, 14, 5);
                        Line(Blue, pen, 2, 11, 2, 14, 5, 14);
                        Line(Blue, pen, 14, 11, 14, 14, 11, 14);
                        Line(Ink, pen, 5, 6, 11, 6);
                        Line(Teal, pen, 5, 10, 9, 10);
                        break;
                    case "btnChapterStats":
                        for (int i = 0; i < 3; i++)
                        {
                            Circle(Ink, Color.Empty, 0, 2.5f, 3 + i * 5, 1);
                            Box(i == 1 ? Teal : Blue, Color.Empty, 0, 5, 2 + i * 5, i == 1 ? 6 : i == 2 ? 8 : 10, 2, 1);
                        }
                        break;
                    case "btnLengthGoal":
                        Circle(Wash, Blue, pen, 8, 8, 6);
                        Circle(Color.Empty, Teal, pen, 8, 8, 3);
                        Circle(Ink, Color.Empty, 0, 8, 8, 1);
                        break;
                    case "btnCaptionIndex":
                        Box(Wash, Ink, pen, 2, 2, 12, 8, 1.5f);
                        Line(Teal, pen, 3, 9, 6, 6, 8, 8, 11, 5, 14, 8);
                        Line(Blue, pen, 3, 13.5f, 13, 13.5f);
                        break;
                    case "btnCrossLinks":
                        using (var p = new GraphicsPath())
                        {
                            p.AddBezier(8, 4, 12, -1, 18, 5, 11, 9);
                            Paint(p, Color.Empty, Blue, 1.6f);
                            p.Reset();
                            p.AddBezier(5, 7, -2, 11, 4, 17, 8, 12);
                            Paint(p, Color.Empty, Teal, 1.6f);
                        }
                        Line(Ink, 1.6f, 5.5f, 10.5f, 10.5f, 5.5f);
                        break;
                    case "btnLiterature":
                        Line(Blue, pen, 4, 2, 2, 2, 2, 14, 4, 14);
                        Line(Blue, pen, 12, 2, 14, 2, 14, 14, 12, 14);
                        Line(Ink, pen, 6, 6, 8, 4.5f, 8, 11.5f);
                        Line(Teal, pen, 6, 11.5f, 10, 11.5f);
                        break;
                    case "btnFormatting":
                        Line(Ink, pen, 1.75f, 5, 1.75f, 2.5f, 9.25f, 2.5f, 9.25f, 5);
                        Line(Ink, 1.55f, 5.5f, 3, 5.5f, 13);
                        Line(Ink, pen, 3.5f, 13.5f, 7.5f, 13.5f);
                        Line(Blue, pen, 10, 7, 12, 5, 14, 7);
                        Line(Blue, pen, 12, 5.5f, 12, 13);
                        Line(Blue, pen, 10, 11.5f, 12, 13.5f, 14, 11.5f);
                        break;
                    case "btnCleanup":
                        Circle(Teal, Color.Empty, 0, 8, 6, 1.55f);
                        Line(Ink, 1.5f, 2, 8.5f, 2, 12, 14, 12, 14, 8.5f);
                        break;
                    case "btnConsistency":
                        Line(Ink, pen, 6, 13, 2, 13, 2, 2.5f, 13.5f, 2.5f, 13.5f, 6);
                        Circle(Blue, Color.Empty, 0, 5, 5.5f, 1.15f);
                        Line(Ink, pen, 2.5f, 11.5f, 7.5f, 7, 9, 8.5f);
                        Line(Teal, 1.6f, 7.5f, 12, 9.5f, 14, 14, 9);
                        break;
                    case "btnCap":
                        Line(Ink, 1.45f, 1.8f, 13, 5.2f, 3, 8.6f, 13);
                        Line(Ink, pen, 3, 10, 7.5f, 10);
                        Circle(Color.Empty, Blue, pen, 11.9f, 10, 2.25f);
                        Line(Blue, pen, 14.15f, 7.5f, 14.15f, 12.75f);
                        break;
                    case "btnDash":
                        Line(Ink, pen, 2.5f, 3.5f, 7, 3.5f);
                        Line(Ink, pen, 2.5f, 7.5f, 12.5f, 7.5f);
                        Line(Blue, pen, 2, 12, 14, 12);
                        Line(Blue, pen, 2, 10.5f, 2, 13.5f);
                        Line(Blue, pen, 14, 10.5f, 14, 13.5f);
                        break;
                    case "btnWord":
                        Polygon(Foam, Ink, pen, 2, 2.5f, 14, 2.5f, 14, 11.5f, 8, 11.5f, 5, 14, 5, 11.5f, 2, 11.5f);
                        Line(Teal, 1.55f, 5, 7, 7, 9, 11, 5);
                        break;
                    case "btnData":
                        Box(Wash, Ink, pen, 2, 4, 12, 8, 1.4f);
                        for (int x = 5; x <= 11; x += 3)
                            Line(x == 8 ? Teal : Blue, pen, x, 4.8f, x, x == 8 ? 9 : 6.5f);
                        break;
                    case "btnItal":
                        Line(Ink, 1.5f, 6.5f, 2.5f, 13, 2.5f);
                        Line(Blue, 2, 10, 3, 6, 13);
                        Line(Ink, 1.5f, 3, 13.5f, 9.5f, 13.5f);
                        break;
                    case "btnSub":
                        Line(Ink, 1.5f, 2, 3.5f, 8, 11);
                        Line(Ink, 1.5f, 8, 3.5f, 2, 11);
                        using (var p = new GraphicsPath())
                        {
                            p.AddBezier(10.25f, 9, 10.75f, 6.5f, 14, 7, 14, 9);
                            p.AddBezier(14, 9, 14, 10.5f, 11.5f, 11.5f, 10, 13.5f);
                            p.AddLine(10, 13.5f, 14, 13.5f);
                            Paint(p, Color.Empty, Blue, pen);
                        }
                        break;
                    case "btnRescan":
                        using (var p = new GraphicsPath())
                        {
                            p.AddArc(2.5f, 2.5f, 11, 11, 5, 311);
                            Paint(p, Color.Empty, Blue, 1.55f);
                        }
                        Line(Blue, 1.55f, 12.5f, 2, 12.5f, 5.75f, 8.75f, 5.75f);
                        break;
                    case "btnPrevious":
                    case "btnNext":
                        int d = name == "btnPrevious" ? -1 : 1;
                        Line(Ink, 1.6f, 8, 8 - d * 5.75f, 8, 8 + d * 5.25f);
                        Line(Blue, 1.6f, 3, 8 + d, 8, 8 + d * 6, 13, 8 + d);
                        break;
                    case "btnRestoreIgnored":
                        using (var p = new GraphicsPath())
                        {
                            p.AddLine(2.5f, 5.5f, 10, 5.5f);
                            p.AddArc(6, 5.5f, 8, 8, 270, 180);
                            p.AddLine(10, 13.5f, 5.5f, 13.5f);
                            Paint(p, Color.Empty, Ink, 1.5f);
                        }
                        Line(Blue, 1.5f, 5.5f, 2, 2, 5.5f, 5.5f, 9);
                        break;
                    case "btnExportSettings":
                        Line(Ink, pen, 7, 14, 2.5f, 14, 2.5f, 2, 11, 2, 11, 5);
                        Line(Ink, pen, 5.5f, 5.5f, 8, 5.5f);
                        Line(Ink, pen, 5.5f, 9, 7, 9);
                        Line(Blue, 1.5f, 11.5f, 7.5f, 11.5f, 13.5f);
                        Line(Blue, 1.5f, 9, 11.5f, 11.5f, 14, 14, 11.5f);
                        break;
                    case "btnExport":
                        Line(Ink, pen, 7, 2.5f, 2.5f, 2.5f, 2.5f, 13.5f, 13.5f, 13.5f, 13.5f, 9);
                        Line(Blue, 1.55f, 6.5f, 9.5f, 13.5f, 2.5f);
                        Line(Blue, 1.55f, 9, 2.5f, 13.5f, 2.5f, 13.5f, 7);
                        break;
                    case "btnCancel":
                        Box(Stop, Color.Empty, 0, 3, 3, 10, 10, 2);
                        break;
                    case "btnAutoOnly":
                        Line(Ink, pen, 9.5f, 7.5f, 14, 2.5f, 2, 2.5f, 6, 7.5f, 6, 13.5f);
                        Line(Teal, 1.6f, 8.5f, 11.5f, 10.5f, 13.5f, 14, 9);
                        break;
                    case "btnFixAll":
                        Line(Blue, 1.6f, 2, 7, 5, 10, 11, 3);
                        Line(Teal, 1.6f, 6.5f, 12, 8, 13.5f, 14, 6.5f);
                        break;
                    case "btnClear":
                        Polygon(Wash, Ink, pen, 2, 10, 9, 2.5f, 13.5f, 7, 7.5f, 13.5f, 5.5f, 13.5f);
                        Line(Blue, 1.4f, 5.5f, 6.5f, 9.5f, 10.5f);
                        Line(Blue, 1.5f, 10.5f, 13.5f, 14, 13.5f);
                        break;
                    case "btnBackup":
                        Polygon(Color.Empty, Ink, pen, 2, 2, 10.5f, 2, 14, 5.5f, 14, 14, 2, 14);
                        Line(Ink, pen, 5, 2.5f, 5, 6, 10, 6, 10, 2.5f);
                        Line(Blue, pen, 5, 13, 5, 9.5f, 11, 9.5f, 11, 13);
                        break;
                    case "btnBackups":
                        using (var p = new GraphicsPath())
                        {
                            p.AddArc(2.5f, 2, 11.5f, 12, 200, 306);
                            Paint(p, Color.Empty, Ink, 1.4f);
                        }
                        Line(Teal, 1.5f, 2, 3.25f, 2, 6.5f, 5.25f, 6.5f);
                        Line(Teal, 1.4f, 8.5f, 5, 8.5f, 8.5f, 10.5f, 10);
                        break;
                    default: throw new ArgumentException("Unknown ribbon command: " + name, nameof(name));
                }
            }

            private void Fold(float x, float y, float size)
            {
                using (var p = new GraphicsPath())
                {
                    p.AddLine(x, y + 1, x, y + size - 2);
                    p.AddArc(x, y + size - 4, 4, 4, 180, -90);
                    p.AddLine(x + 2, y + size, x + size - 1, y + size);
                    Paint(p, Wash, Ink, 1.8f);
                }
            }

            private void Quote(float x, Color top, Color bottom)
            {
                using (var p = new GraphicsPath())
                using (var brush = new LinearGradientBrush(new PointF(x, 5), new PointF(x + 5, 19), top, bottom))
                {
                    p.AddBezier(x + 9, 10, x + 9, 16, x + 6, 19, x + 1.5f, 20);
                    p.AddBezier(x + 1.5f, 20, x + .5f, 20, x, 18.5f, x + 1, 18);
                    p.AddBezier(x + 1, 18, x + 3.75f, 16.5f, x + 5, 15, x + 5, 13);
                    p.AddLine(x + 5, 13, x + 3, 13);
                    p.AddArc(x, 7, 6, 6, 90, 90);
                    p.AddArc(x, 5, 6, 6, 180, 90);
                    p.AddArc(x + 3, 5, 6, 6, 270, 90);
                    p.CloseFigure();
                    g.FillPath(brush, p);
                }
            }

            private void Lens(float x, float y, float radius, float end, float width)
            {
                float edge = radius * .7071f;
                Line(Blue, width + 1, x + edge, y + edge, end, end);
                Circle(Wash, Blue, width, x, y, radius);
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

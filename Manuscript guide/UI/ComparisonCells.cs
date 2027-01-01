using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed class ComparisonCells : Decorator
    {
        public static readonly DependencyProperty RowProperty = DependencyProperty.Register("Row", typeof(ComparisonRow),
            typeof(ComparisonCells), new PropertyMetadata(null, (sender, e) => ((ComparisonCells)sender).Draw(e.NewValue as ComparisonRow)));
        public ComparisonCells() { }
        private static Brush Deleted => ComparisonView.Shade("#FFF5F3", "#3C2326", SystemColors.WindowBrush);
        private static Brush Added => ComparisonView.Shade("#EFF9F2", "#173628", SystemColors.WindowBrush);
        private static Brush Minus => ComparisonView.Shade("#FFD5CD", "#743538", SystemColors.HighlightBrush);
        private static Brush Plus => ComparisonView.Shade("#BEECCB", "#205735", SystemColors.HighlightBrush);
        private static Brush Red => ComparisonView.Shade("#993B32", "#FFADA6", SystemColors.WindowTextBrush);
        private static Brush Green => ComparisonView.Shade("#10653E", "#86D69F", SystemColors.WindowTextBrush);
        private static Brush Gap => ComparisonView.Shade("#F5F6F8", "#292929", SystemColors.WindowBrush);

        private static Brush Found => ComparisonView.Shade("#FFD867", "#FFD867", SystemColors.HighlightBrush);
        internal static readonly DependencyProperty MarkerProperty = DependencyProperty.Register("Marker", typeof(ComparisonMarker),
            typeof(ComparisonCells), new PropertyMetadata(null, (s, e) => ((ComparisonCells)s).ChangeMarker(
                e.OldValue as ComparisonMarker, e.NewValue as ComparisonMarker)));
        private ComparisonRow row;
        private List<ComparisonRow.Span> left, right;
        private int page;
        internal const int PageSize = 3000;
        private ComparisonMarker Marker => GetValue(MarkerProperty) as ComparisonMarker;

        private void ChangeMarker(ComparisonMarker old, ComparisonMarker current)
        {
            if (row != null && (old?.Reversed != current?.Reversed || old?.Hit?.Row == row || current?.Hit?.Row == row))
                Draw(row);
        }

        private void Draw(ComparisonRow value)
        {
            Child = null;
            if (row != value)
            {
                row = value;
                left = right = null;
                if (row == null) return;
                row.Highlights(out left, out right);
                page = left.Count > 0 ? PageFor(row.Left, left[0].Start) :
                    right.Count > 0 ? PageFor(row.Right, right[0].Start) : 0;
            }
            if (row == null) return;
            bool reversed = Marker?.Reversed == true;
            var hit = Marker?.Hit;
            if (hit?.Row != row) hit = null;
            if (hit != null) page = PageFor(hit.Left ? row.Left : row.Right, hit.Start);
            int pages = (Math.Max(row.Left?.Length ?? 0, row.Right?.Length ?? 0) + PageSize - 1) / PageSize;
            if (pages <= 1) { Child = RenderPair(reversed, hit); return; }

            // Only format one section of a very long paragraph. Both panes stay on the
            // same page. Reversing columns keeps the section selected by the reader.
            var panel = new DockPanel();
            var nav = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(12,8,12,8) };
            var back = new Button { Content = "上一节", Padding = new Thickness(8,2,8,2) };
            var forward = new Button { Content = "下一节", Padding = new Thickness(8,2,8,2) };
            var label = new TextBlock { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12,0,12,0) };
            AutomationProperties.SetLiveSetting(label, AutomationLiveSetting.Polite);
            nav.Children.Add(back); nav.Children.Add(label); nav.Children.Add(forward);
            DockPanel.SetDock(nav, Dock.Top);
            panel.Children.Add(nav);
            var cells = new Decorator();
            panel.Children.Add(cells);
            void Display(int target)
            {
                page = target;
                ComparisonView.Announce(label, $"长段分节  {page + 1} / {pages}");
                back.IsEnabled = page > 0;
                forward.IsEnabled = page + 1 < pages;
                cells.Child = RenderPair(reversed, hit);
            }
            back.Click += (s,e) => Display(page - 1);
            forward.Click += (s,e) => Display(page + 1);
            Display(page);
            Child = panel;
        }

        internal static int PageFor(string text, int offset)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            offset = Math.Min(offset, text.Length - 1);
            int page = offset / PageSize;
            return offset >= Boundary(text, (page + 1) * PageSize) ? page + 1 : page;
        }

        private static int Boundary(string text, int index) => ManuscriptParagraphRestore.Boundary(text, index);

        private Grid RenderPair(bool reversed, ComparisonHit hit)
        {
            var grid = ComparisonView.Columns();
            for (int col = 0; col < 2; col++)
            {
                bool old = col == 0, sourceLeft = old != reversed;
                string text = sourceLeft ? row.Left : row.Right;
                int number = sourceLeft ? row.LeftNumber : row.RightNumber;
                string sign = row.Changed && text != null ? (old ? "− " : "+ ") : "";
                var cell = new DockPanel { Margin = new Thickness(8,12,16,12) };
                var numberLabel = new TextBlock { Text = number == 0 ? "—" : sign + number, FontSize = 12,
                    Foreground = row.Changed && text != null ? (old ? Red : Green) : ComparisonView.Muted,
                    TextAlignment = TextAlignment.Right, MinWidth = 38, Margin = new Thickness(0,2,12,0) };
                DockPanel.SetDock(numberLabel, Dock.Left);
                cell.Children.Add(numberLabel);
                var paragraph = new TextBlock { Foreground = string.IsNullOrEmpty(text) ? ComparisonView.Muted : ComparisonView.Ink,
                    TextWrapping = TextWrapping.Wrap, FontSize = 16, LineHeight = 26 };
                if (text == null) paragraph.Text = "";
                else if (text.Length == 0) paragraph.Text = "（空段）";
                else Fill(paragraph, text, sourceLeft ? left : right, old, hit?.Left == sourceLeft ? hit : null);
                cell.Children.Add(paragraph);
                var border = new Border { Child = cell, BorderBrush = ComparisonView.Rule,
                    BorderThickness = new Thickness(col,0,0,1), Background = text == null ? Gap :
                        row.Changed ? (old ? Deleted : Added) : ComparisonView.Paper };
                Grid.SetColumn(border, col);
                grid.Children.Add(border);
            }
            return grid;
        }

        private void Fill(TextBlock paragraph, string text, List<ComparisonRow.Span> edits, bool old, ComparisonHit hit)
        {
            int start = Boundary(text, page * PageSize), end = Boundary(text, (page + 1) * PageSize);
            // A hit on the seam belongs to its first section; do not split or duplicate it.
            if (hit != null)
            {
                if (start > hit.Start && start < hit.End) start = hit.End;
                if (end > hit.Start && end < hit.End) end = hit.End;
            }
            if (start == end) { paragraph.Text = "（本侧段落已结束）"; return; }
            void Append(int stop, bool changed)
            {
                while (start < stop)
                {
                    bool focused = hit != null && start >= hit.Start && start < hit.End;
                    int next = stop;
                    if (focused) next = Math.Min(stop, hit.End);
                    else if (hit != null && start < hit.Start) next = Math.Min(stop, hit.Start);
                    var run = new Run(text.Substring(start, next - start));
                    if (changed)
                    {
                        run.Background = old ? Minus : Plus;
                        run.TextDecorations = old ? TextDecorations.Strikethrough : TextDecorations.Underline;
                    }
                    if (focused) { run.Background = Found; run.Foreground = Brushes.Black; run.FontWeight = FontWeights.Bold; }
                    if (SystemParameters.HighContrast && (focused || changed)) run.Foreground = SystemColors.HighlightTextBrush;
                    paragraph.Inlines.Add(run);
                    if (focused && start == hit.Start)
                    {
                        // ScrollIntoView selects the pair. Reveal the actual line even if a
                        // paragraph is taller than the entire comparison window.
                        paragraph.Loaded += (s, e) => paragraph.Dispatcher.BeginInvoke(
                            System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                            {
                                if (!paragraph.IsVisible || !run.ContentStart.HasValidLayout) return;
                                var rect = run.ContentStart.GetCharacterRect(LogicalDirection.Forward);
                                if (!rect.IsEmpty) { rect.Inflate(0, 16); paragraph.BringIntoView(rect); }
                            }));
                    }
                    start = next;
                }
            }
            foreach (var edit in edits)
            {
                if (edit.End <= start || edit.Start >= end) continue;
                Append(Math.Max(start, edit.Start), false);
                Append(Math.Min(end, edit.End), true);
            }
            Append(end, false);
        }
    }
}

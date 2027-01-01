using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunReviewIndexTests()
        {
            Run("Review index agrees with pairwise overlap checks across scopes and mutations", () =>
            {
                var random = new Random(471);
                var rows = Enumerable.Range(0, 120).Select(n =>
                {
                    var item = Row(random.Next(420), new string('X', random.Next(1, 10)), "Y", n % 5 != 0);
                    item.RuleId = n % 3 == 0 ? "first" : "second";
                    item.IsIgnored = n % 11 == 0;
                    item.IsFixed = n % 13 == 0;
                    return item;
                }).ToList();
                rows.Add(null);
                var index = new ReviewPlan.Index(rows);
                for (int n = 0; n < 40; n++)
                {
                    if (!index.Matches(rows)) index = new ReviewPlan.Index(rows);
                    var filter = (ReviewFilter)(n % 4);
                    var scope = n % 3 == 0 ? null : new ReviewScope(15, 325);
                    string rule = n % 5 == 0 ? "first" : null;
                    bool ordered = (n / 4) % 2 == 0;
                    var plan = ReviewPlan.FromIndex(index, "", filter, rule, scope, ordered);
                    var live = rows.Where(r => r != null && !r.IsIgnored).ToList();
                    var candidates = live.Where(r => !r.IsFixed && r.CanAutoFix).ToList();
                    var conflicts = new HashSet<IssueItem>(candidates.Where(r =>
                        candidates.Any(s => r != s && r.Start < s.End && s.Start < r.End)));
                    bool Ready(IssueItem r) => !r.IsFixed && r.CanAutoFix && !conflicts.Contains(r);
                    var expected = live.Where(r => (scope == null || scope.Contains(r)) && (rule == null || rule == r.RuleId) &&
                        (filter == ReviewFilter.All || (filter == ReviewFilter.Fixed ? r.IsFixed :
                            filter == ReviewFilter.Automatic ? Ready(r) : !r.IsFixed && !Ready(r))));
                    if (ordered) expected = expected.OrderBy(r => r.Start).ThenBy(r => r.End);
                    AssertTrue(plan.Visible.SequenceEqual(expected) && plan.Conflicts.SetEquals(conflicts) &&
                        plan.Changes.SequenceEqual(expected.Where(Ready).OrderByDescending(r => r.Start)), "index mismatch " + n);
                    var item = rows[n];
                    item.End += 1;
                    AssertTrue(!index.Matches(rows), "geometry mutation not detected");
                    item.IsIgnored = !item.IsIgnored;
                }
                var single = Row(8, "X", "Y");
                var sample = new List<IssueItem> { single };
                var saved = new ReviewPlan.Index(sample);
                single.IsFixed = true;
                AssertTrue(!saved.Matches(sample), "stale fixed result");
                single.IsFixed = false;
                single.CanAutoFix = false;
                AssertTrue(!saved.Matches(sample), "stale eligibility");
                single.CanAutoFix = true;
                single.IsIgnored = true;
                AssertTrue(!saved.Matches(sample), "stale ignore state");
            });
            Run("Native pane picker, Windows contrast colors and marker independence", () =>
            {
                var pane = new TaskPaneWPFControl();
                try
                {
                    var picker = (ComboBox)pane.FindName("cmbIssueRule");
                    var marker = (Border)pane.FindName("keywordDefaultChip");
                    var before = marker.Background;
                    pane.ApplyPanePalette(true);
                    AssertTrue(picker.IsTextSearchEnabled && TextSearch.GetTextPath(picker) == "Label" &&
                        pane.Background == SystemColors.WindowBrush && pane.Foreground == SystemColors.WindowTextBrush &&
                        pane.FindResource("PanePrimary") == SystemColors.HighlightBrush &&
                        pane.FindResource("PaneOnAccent") == SystemColors.HighlightTextBrush, "contrast palette or native picker");
                    pane.ApplyPanePalette(false);
                    AssertTrue(before == marker.Background && pane.Background == pane.FindResource("PaneSurface"), "appearance altered document swatch");
                }
                finally { pane.Shutdown(); }
            });
            Run("Word theme takes priority over Windows and safely falls back to app mode", () =>
            {
                foreach (var light in new int?[] { null, 0, 1 })
                {
                    AssertTrue(WordAppearance.Resolve(3, light) == WordTheme.DarkGray &&
                        WordAppearance.Resolve(4, light) == WordTheme.Black &&
                        WordAppearance.Resolve(5, light) == WordTheme.White &&
                        WordAppearance.Resolve(7, light) == WordTheme.Colorful, "explicit Office setting ignored");
                    foreach (var office in new int?[] { null, 6, -1, 999 })
                        AssertTrue(WordAppearance.Resolve(office, light) == (light == 0 ? WordTheme.Black : WordTheme.White),
                            "Windows app mode fallback");
                }
                AssertTrue(WordAppearance.Resolve(null, 99) == WordTheme.White, "unknown theme default");
            });
            Run("Word palette refresh preserves drafts, contrast and explicit overrides without rebuilding unchanged resources", () =>
            {
                var pane = new TaskPaneWPFControl();
                var theme = (ComboBox)pane.FindName("paneTheme");
                int original = theme.SelectedIndex;
                try
                {
                    theme.SelectedIndex = 0;
                    AssertTrue((string)((ComboBoxItem)theme.Items[0]).Content == "跟随 Word" &&
                        FluentPalette.Current == WordAppearance.Read(), "automatic Word default");
                    if (SystemParameters.HighContrast) return;
                    var marker = (Border)pane.FindName("keywordDefaultChip");
                    var input = (TextBox)pane.FindName("txtKeywordInput");
                    input.Text = "MoS₂";
                    var swatch = marker.Background;
                    var backgrounds = new HashSet<Color>();
                    foreach (var color in new[] { WordTheme.White, WordTheme.Colorful, WordTheme.DarkGray, WordTheme.Black })
                    {
                        pane.RefreshFromWord(color);
                        CheckPaneContrast(pane);
                        var surface = pane.Background;
                        backgrounds.Add(((SolidColorBrush)surface).Color);
                        AssertTrue(FluentPalette.Current == color && FluentPalette.Dark ==
                            (color == WordTheme.Black || color == WordTheme.DarkGray), "Office palette mismatch");
                        pane.RefreshFromWord(color);
                        AssertTrue(surface == pane.Background && swatch == marker.Background && input.Text == "MoS₂",
                            "unchanged theme reallocated or lost the draft");
                        if (color == WordTheme.DarkGray) RenderProfileElement(pane,320,780,"overview-gray-320");
                    }
                    AssertTrue(backgrounds.Count == 3, "gray should be distinct from black and white");
                    theme.SelectedIndex = 1;
                    pane.RefreshFromWord(WordTheme.Black);
                    AssertTrue(!FluentPalette.Dark, "automatic override replaced manual light");
                    theme.SelectedIndex = 2;
                    pane.RefreshFromWord(WordTheme.White);
                    AssertTrue(FluentPalette.Dark, "automatic override replaced manual dark");
                    theme.SelectedIndex = 0;
                    pane.ApplyPanePalette(true);
                    pane.RefreshFromWord(WordTheme.DarkGray);
                    AssertTrue(pane.Background == SystemColors.WindowBrush, "Office overrides contrast");
                    pane.ApplyPanePalette(false);
                    AssertTrue(FluentPalette.Current == WordAppearance.Read(), "Word selection not restored");
                }
                finally
                {
                    theme.SelectedIndex = original;
                    pane.ApplyPanePalette(SystemParameters.HighContrast);
                    pane.Shutdown();
                }
            });
            Run("Fluent themes share the session selection, preserve swatches and stay local to the add-in", () =>
            {
                var pane = new TaskPaneWPFControl();
                var chooser = (ComboBox)pane.FindName("paneTheme");
                int original = chooser.SelectedIndex;
                TaskPaneWPFControl second = null;
                object applicationBrush = Application.Current?.Resources["PaneSurface"];
                var marker = (Border)pane.FindName("keywordDefaultChip");
                var swatch = marker.Background;
                try
                {
                    AssertTrue(chooser.Items.Count == 3 && original == FluentPalette.Mode, "theme picker initialization");
                    chooser.SelectedIndex = 1;
                    var light = pane.Background;
                    AssertTrue(!FluentPalette.Dark, "explicit light choice");
                    if (!SystemParameters.HighContrast) CheckPaneContrast(pane);
                    chooser.SelectedIndex = 2;
                    second = new TaskPaneWPFControl();
                    var other = (ComboBox)second.FindName("paneTheme");
                    AssertTrue(other.SelectedIndex == 2 && FluentPalette.Dark == !SystemParameters.HighContrast &&
                        marker.Background == swatch,
                        "new pane lost session preference");
                    if (!SystemParameters.HighContrast)
                    {
                        CheckPaneContrast(pane);
                        AssertTrue(((SolidColorBrush)light).Color != ((SolidColorBrush)pane.Background).Color,
                            "dark surface did not change");
                        RenderProfileElement(pane, 320, 780, "overview-dark-320");
                        void Snapshot(ReviewCommand command, string page)
                        {
                            pane.RunReviewCommandAsync(command).GetAwaiter().GetResult();
                            var target = (Grid)pane.FindName("panel" + page);
                            AssertTrue(target.Visibility == Visibility.Visible, "dark launcher " + page);
                            RenderProfileElement(pane, 320, 780, page.ToLowerInvariant() + "-dark-320");
                        }
                        Snapshot(ReviewCommand.OpenManuscript, "Format");
                        Snapshot(ReviewCommand.OpenLanguage, "Language");
                        Snapshot(ReviewCommand.OpenScience, "Science");
                        Snapshot(ReviewCommand.OpenSearch, "Keyword");
                        Snapshot(ReviewCommand.OpenRepairs, "Repairs");
                        Snapshot(ReviewCommand.OpenTools, "Rules");
                        // Opening settings reloads the actual manuscript color from the current profile.
                        swatch = marker.Background;
                        AssertTrue(((FrameworkElement)pane.FindName("panelRules")).Visibility == Visibility.Visible &&
                            chooser.ActualWidth > 40 && chooser.ActualWidth <= 320, "theme picker hidden or clipped");
                    }
                    var popup = new Border();
                    FluentPalette.Apply(popup);
                    AssertTrue(((SolidColorBrush)popup.Resources["PaneSurface"]).Color ==
                        ((SolidColorBrush)pane.Background).Color && popup.Resources.Contains("PaneSuccess"), "dialog palette mismatch");
                    pane.ApplyPanePalette(true);
                    FluentPalette.Apply(popup);
                    AssertTrue(!FluentPalette.Dark && pane.Background == SystemColors.WindowBrush &&
                        popup.Resources["PanePrimaryPressed"] == SystemColors.HighlightBrush &&
                        pane.Resources["PaneFocus"] == SystemColors.WindowTextBrush &&
                        pane.Resources["PaneField"] == SystemColors.WindowBrush && chooser.SelectedIndex == 2,
                        "high contrast did not override and preserve the requested theme");
                    pane.ApplyPanePalette(false);
                    AssertTrue(FluentPalette.Dark == !SystemParameters.HighContrast, "dark preference lost after contrast override");
                    other.SelectedIndex = 1;
                    AssertTrue(chooser.SelectedIndex == 1 && !FluentPalette.Dark &&
                        ((SolidColorBrush)pane.Background).Color == ((SolidColorBrush)light).Color,
                        "existing panes did not switch together");
                    chooser.SelectedIndex = 0;
                    AssertTrue(other.SelectedIndex == 0 && swatch == marker.Background &&
                        applicationBrush == Application.Current?.Resources["PaneSurface"], "host or document colors changed");
                }
                finally
                {
                    chooser.SelectedIndex = original;
                    pane.ApplyPanePalette(SystemParameters.HighContrast);
                    second?.Shutdown();
                    pane.Shutdown();
                }
            });
        }

        private static void CheckPaneContrast(FrameworkElement pane)
        {
            double Linear(byte channel)
            {
                double c = channel / 255.0;
                return c <= 0.04045 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);
            }
            double Luminance(string key)
            {
                var brush = (SolidColorBrush)pane.Resources["Pane" + key];
                AssertTrue(brush.IsFrozen && brush.Color.A == 255, "unfrozen or translucent " + key);
                var c = brush.Color;
                return 0.2126 * Linear(c.R) + 0.7152 * Linear(c.G) + 0.0722 * Linear(c.B);
            }
            void Check(string text, string surface, double required)
            {
                double a = Luminance(text), b = Luminance(surface);
                double ratio = (Math.Max(a,b) + 0.05) / (Math.Min(a,b) + 0.05);
                AssertTrue(ratio >= required, text + " on " + surface + " contrast " + ratio);
            }
            foreach (var bg in new[] { "Surface", "Field", "Quiet", "Subtle", "Hover", "Pressed", "Selection" })
            {
                foreach (var fg in new[] { "Text", "Secondary", "Accent", "Warning", "Priority", "Success" })
                    Check(fg, bg, 4.5);
                foreach (var fg in new[] { "Focus", "Outline", "Disabled" }) Check(fg, bg, 3);
            }
            foreach (var bg in new[] { "Primary", "PrimaryHover", "PrimaryPressed", "Status" }) Check("OnAccent", bg, 4.5);
        }
    }
}

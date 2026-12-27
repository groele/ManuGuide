using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Models;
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
        }
    }
}

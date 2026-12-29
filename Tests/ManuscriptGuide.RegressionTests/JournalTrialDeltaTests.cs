using System;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunJournalTrialDeltaTests()
        {
            var token = CancellationToken.None;
            JournalStandard Plan(string script = "") => new JournalStandard
            {
                Name = "SECRET_NAME", GuidelineSource = "SECRET_SOURCE", GuidelineRevision = "SECRET_REV",
                ReviewedOn = "2026-12-27", RuleScript = script, ScriptEnabled = script.Length > 0
            };
            JournalRule Term(string word, string target) => new JournalRule
            {
                Category = "SECRET_CATEGORY", Note = "SECRET_NOTE", Source = word, Replacement = target,
                WholeWord = true, MatchCase = false, AllowFix = true
            };

            Run("Trial delta pairs duplicate semantic rules across reorder, new identifiers and script line changes", () =>
            {
                var prior = Plan("rule \"SECRET\" \"afm\" -> upper word nocase");
                prior.Rules.Add(Term("firstterm", "Corrected"));
                prior.Rules.Add(Term("firstterm", "Corrected"));
                var revised = Plan("# note\n\nrule \"changed\" \"FIRSTTERM\" -> \"Corrected\" word nocase");
                revised.Rules.Add(Term("afm", "AFM"));
                revised.Rules[0].Category = "Other";
                revised.Rules.Add(Term("SEM", "SEM"));
                var result = JournalTrial.Run(prior, revised, "firstterm afm sem", token);
                var delta = result.Delta;
                AssertTrue(result.ReviewCount == 3 && delta.Added == 1 && delta.Continuing == 2 &&
                    delta.Cleared == 0 && delta.Outside == 1 && delta.Indeterminate == 0 &&
                    !result.Details.Contains("SECRET") && !result.Details.Contains("firstterm") &&
                    !result.Details.Contains("Corrected") && !result.Details.Contains("AFM") &&
                    result.Details.Contains("范围变更 1") && result.Details.Contains("新增 · 待确认"),
                    "IDs, category, source kind or line number altered a comparison");
                AssertTrue(JournalTrial.Run(null, revised, "firstterm afm sem", token).Delta == null,
                    "missing baseline manufactured a comparison");
            });

            Run("Trial delta separates relaxed limits from waived checks, missing text evidence and revised targets", () =>
            {
                var prior = Plan("limit abstract_words 2\nrequire funding");
                prior.Rules.Add(Term("testword", "EXAMPLE"));
                var revised = Plan("limit abstract_words 4");
                revised.Rules.Add(Term("testword", "CHANGED"));
                const string sample = "Abstract\nOne two three.\nIntroduction\ntestword";
                var different = JournalTrial.Run(prior, revised, sample, token);
                AssertTrue(different.Delta.Cleared == 1 && different.Delta.Added == 1 &&
                    different.Delta.Outside == 2 && different.Delta.Continuing == 0 &&
                    !different.Details.Contains("testword") && !different.Details.Contains("EXAMPLE"),
                    "changed target or removed funding counted as resolved");
                revised.Rules[0].Enabled = false;
                var disabled = JournalTrial.Run(prior, revised, sample, token);
                AssertTrue(disabled.Delta.Cleared == 1 && disabled.Delta.Added == 0 &&
                    disabled.Delta.Outside == 2 && disabled.ReviewCount == 0, "disabled rule counted as resolved");
                var uncertain = JournalTrial.Run(prior, prior, "References\nSECRET", token);
                AssertTrue(uncertain.Delta.Indeterminate > 0 && uncertain.Delta.Cleared == 0 &&
                    uncertain.Delta.Outside == 0 && uncertain.Delta.Added == 0, "missing evidence retired a finding");
            });

            Run("Trial delta identifies required sections by normalized aliases rather than displayed positions", () =>
            {
                var prior = Plan("section \"SECRET_A\" [\"Example\"]\nsection \"SECRET_B\"");
                var revised = Plan("section \"SECRET_B\"\nsection \"EXAMPLE\" [\"secret_a\"]");
                var result = JournalTrial.Run(prior, revised, "Introduction\nSample text.", token);
                AssertTrue(result.Delta.Continuing == 2 && result.Delta.Added == 0 && result.Delta.Outside == 0 &&
                    !result.Details.Contains("SECRET") && !result.Details.Contains("Example"), "section reorder changed identity");
                revised.RuleScript = "section \"SECRET_C\"\nsection \"SECRET_B\"";
                result = JournalTrial.Run(prior, revised, "Introduction\nSample text.", token);
                AssertTrue(result.Delta.Continuing == 1 && result.Delta.Added == 1 && result.Delta.Outside == 1 &&
                    result.Delta.Cleared == 0 && !result.Details.Contains("SECRET"), "new section reused prior ordinal");
            });

            Run("Trial delta covers conditional declarations and refuses to infer file coverage from a sample", () =>
            {
                const string sample = "Introduction\nSynthetic example.";
                var prior = Plan("study humans yes");
                var next = Plan("study humans no\nfile response 1 1");
                var result = JournalTrial.Run(prior, next, sample, token);
                AssertTrue(result.ReviewCount == 0 && result.UnknownCount == 1 && result.Delta.Outside == 2 &&
                    result.Delta.Cleared == 0 && result.Delta.Indeterminate == 1 &&
                    result.Details.Contains("多文件核对"), "no or attachments indicated compliance");
                next.RuleScript = "study humans yes\nstudy animals unknown";
                result = JournalTrial.Run(prior, next, sample, token);
                AssertTrue(result.Delta.Continuing == 2 && result.Delta.Indeterminate == 1 &&
                    result.Delta.Cleared == 0 && result.Delta.Added == 0, "independent conditions were conflated");
            });

            Run("Team review reports same-version drift and incomplete provenance without leaking identifiers or grants", () =>
            {
                var prior = Plan();
                prior.Rules.Add(Term("SECRET_WORD", "SECRET_TARGET"));
                var before = RevisionSettings(prior);
                var copy = prior.Copy();
                var same = new JournalRevision(before, prior, copy);
                AssertTrue(!same.Review.Contains("维护者核实") && same.Review.Contains("与当前相同") &&
                    !same.Review.Contains("SECRET"), "new IDs or cleared grants caused version warning");
                copy.Rules[0].Replacement = "SECRET_NEW";
                copy.ReviewedOn = "2026-12-26";
                var changed = new JournalRevision(before, prior, copy);
                AssertTrue(changed.Review.Contains("维护者核实") && changed.Review.Contains("早于") &&
                    changed.Review.Contains("2026-12-26") && !changed.Review.Contains("SECRET") &&
                    changed.Details.Contains("维护者核实") && changed.Candidate.Rules.All(r => !r.AllowFix),
                    "revision drift missing or disclosing raw metadata");
                copy.GuidelineRevision = "";
                var partial = new JournalRevision(before, null, copy);
                AssertTrue(partial.Review.Contains("未指定对照") && partial.Review.Contains("补全") &&
                    !partial.Review.Contains("SECRET"), "unverified metadata described as complete");
            });

            RunBackupTest("Team review tab retains only a current, shareable comparison at narrow and wide sizes", async root =>
            {
                var current = Plan("require funding");
                var copy = Plan("require data\n# SECRET_SCRIPT " + new string('x', 2048));
                copy.Name = "SECRET_" + new string('z', 53);
                copy.GuidelineRevision = "SECRET_" + new string('v', 53);
                copy.GuidelineSource = "SECRET_" + new string('s', 505);
                var view = new TrialView(new JournalRevisionDialog(RevisionSettings(current), current, copy, root));
                var tab = view.Tabs.Items.OfType<TabItem>().Single(v => Equals(v.Header, "复核"));
                var review = (TextBox)tab.Content;
                view.Form.OpenTrial("Introduction\nSECRET_AUTHOR sample.");
                await view.Form.RunTrialAsync();
                view.Tabs.SelectedItem = tab;
                foreach (var bounds in new[] { new Size(342, 371), new Size(610, 610) })
                {
                    view.Form.Measure(bounds);
                    view.Form.Arrange(new Rect(bounds));
                    view.Form.UpdateLayout();
                    CheckBackup(review.ActualWidth > 0 && review.ActualWidth <= bounds.Width && review.IsReadOnly &&
                        view.Form.Children.OfType<TextBlock>().All(x => x.Visibility != Visibility.Visible || !x.Text.Contains("SECRET")) &&
                        !review.CanUndo && review.Text.Contains("新增待确认 1") && !review.Text.Contains("SECRET"),
                        "review cropped or leaked input");
                }
                view.Tabs.SelectedIndex = 0;
                CheckBackup(view.Form.Children.OfType<TextBlock>().Any(x =>
                    x.Visibility == Visibility.Visible && x.Text.Contains("SECRET")), "local identity not restored");
                view.Sample.AppendText(" updated");
                CheckBackup(review.Text.Contains("暂无试跑") && !review.Text.Contains("新增待确认"), "stale shared result");
                view.Form.CloseTrial();
                CheckBackup(review.Text.Length == 0 && !review.CanUndo, "closed summary retained results");
            });
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionCatalogTests()
        {
            Run("Submission catalog keeps stable identifiers, rejects duplicates and selects a single citation mode", () =>
            {
                var items = SubmissionProviders.Catalog;
                AssertTrue(items[0] == SubmissionProviders.Host && items.Count(p => p.Source == SubmissionSource.Word) == 1,
                    "Word must be the only host provider");
                try { SubmissionProviders.Validate(items.Concat(new[] { items[1] })); throw new Exception("duplicate identifier accepted"); }
                catch (ArgumentException) { }
                foreach (var template in ManuscriptProfile.Choices)
                {
                    JournalScriptCompiler.CompilePlan(template.Source, false, out var policy);
                    foreach (bool blind in new[] { true, false })
                    {
                        var active = SubmissionProviders.For(policy, blind).ToList();
                        AssertTrue(active.Count(p => p.Id.StartsWith("citations.", StringComparison.Ordinal)) == 1 &&
                            active.Any(p => p.Id == "privacy.blind") == blind && !active.Any(p => p.Id == "length.body"),
                            "template inadvertently enabled a new check");
                    }
                }
                var normal = SubmissionReport.Build(DateTime.UtcNow, new List<SubmissionCheck>(), SubmissionSample, CancellationToken.None);
                AssertTrue(normal.Groups.Select(g => g.Provider.Id).SequenceEqual(new[] { "word.file", "structure.summary", "text.readiness", "citations.numbered" }) &&
                    normal.CoverageDetail.Contains("未设置正文上限") && normal.CoverageDetail.Contains("未开启双盲核验"), "default coverage");
            });
            Run("Submission reuse never relies on a translated label or ordinal, and blind titles fail closed", () =>
            {
                var first = SubmissionProviders.Catalog.Single(p => p.Id == "structure.sections");
                SubmissionProvider Copy(string id, string name, int revision, SubmissionDisclosure disclosure) =>
                    new SubmissionProvider(id, revision, name, first.Source, disclosure, first.InactiveReason, first.Enabled, first.Inspect);
                var row = new SubmissionCheck(SubmissionLevel.Info, "DO_NOT_EXPORT", "检查完毕");
                var group = new SubmissionReport.Group(first, new[] { row });
                AssertTrue(group.ExportTitle(row, true) == "章节核验项" && group.ExportTitle(row, false) == row.Title &&
                    group.CanReuse(Copy(first.Id, "Changed caption", first.Revision, first.Disclosure)) &&
                    !group.CanReuse(Copy("other.id", first.Name, first.Revision, first.Disclosure)) &&
                    !group.CanReuse(Copy(first.Id, first.Name, first.Revision + 1, first.Disclosure)) &&
                    !group.CanReuse(Copy(first.Id, first.Name, first.Revision, SubmissionDisclosure.Summary)) &&
                    !new SubmissionReport.Group(first, new[] { new SubmissionCheck(SubmissionLevel.Unknown, "?", "?") }).CanReuse(first) &&
                    !new SubmissionReport.Group(SubmissionProviders.Host, new[] { row }).CanReuse(SubmissionProviders.Host),
                    "reuse or disclosure tied to caption, position, or unchecked result");
            });
            Run("Body limits survive journal edits and cannot confer write consent or emit anonymous names", () =>
            {
                foreach (string invalid in new[] { "body_words 0", "body_han 500001", "body_han 1.5", "body_words -1", "body_han 1 fix" })
                {
                    try { JournalScriptCompiler.Compile("limit " + invalid, true); throw new Exception("unsafe length limit"); }
                    catch (InvalidDataException) { }
                }
                var journal = new JournalStandard { Name = "PRIVATE_STANDARD", ScriptEnabled = true, RuleScript =
                    "limit body_words 500000\nlimit body_han 1\nsection \"PRIVATE_INTRO\" [\"Introduction\"]\ncitations manual" };
                AssertTrue(new SubmissionPolicyForm(journal.RuleScript).EditedSource() == journal.RuleScript &&
                    new ManuscriptProfileForm(journal.RuleScript).EditedSource() == journal.RuleScript &&
                    JournalScriptCompiler.Compile(journal.RuleScript, true).Count == 0, "policy edited other statements or generated changes");
                var report = SubmissionReport.Create(DateTime.UtcNow, new List<SubmissionCheck>(), "Introduction\rTest 中文\rReferences\r",
                    CancellationToken.None, journal, true);
                string html = report.ToHtml();
                AssertTrue(report.Groups.Single(g => g.Provider.Id == "length.body").Rows.Any(r => r.Level == SubmissionLevel.Attention) &&
                    report.CoverageDetail.Contains("人工核对") && !html.Contains("PRIVATE") &&
                    html.Contains("必需章节 1") && html.Contains("data-check=\"length.body\" data-revision=\"3\""),
                    "missing length violation, manual mode or blind disclosure");
                var missing = SubmissionReport.Create(DateTime.UtcNow, new List<SubmissionCheck>(), "Introduction\rNo end",
                    CancellationToken.None, journal, false);
                AssertTrue(missing.CoverageDetail.Contains("正文篇幅 · 未核验"), "uncertain coverage marked complete");
            });
            RunBackupTest("Coverage and body length views remain readable and journal changes do not retain old limits", root =>
            {
                var pane = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                    Find<Button>("btnSubmission").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    var journal = new JournalStandard { Name = "材料学报 · 研究论文", ScriptEnabled = true,
                        RuleScript = "limit body_words 10\nlimit body_han 30\nchecks configured" };
                    string sample = "薄膜光学\r1. Introduction\rThin films show a change in the intensity under linearly polarized light [1].\r" +
                        "2. 结论\r样品的光学响应随厚度变化。\rReferences\r[1] Example.";
                    var file = new List<SubmissionCheck> { new SubmissionCheck(SubmissionLevel.Info, "保存状态", "文档已保存。") };
                    var report = SubmissionReport.Create(new DateTime(2026, 12, 27, 12, 0, 0), file, sample, CancellationToken.None, journal, false);
                    pane.DisplaySubmission(report, "length");
                    var coverage = Find<Expander>("submissionCoverage");
                    coverage.IsExpanded = true;
                    RenderProfilePage(pane, "coverage", "submissionCoverage", "submissionCoverageText", "btnSubmissionRun");
                    coverage.IsExpanded = false;
                    var group = Find<ComboBox>("submissionGroup");
                    group.SelectedIndex = 3;
                    CheckBackup(Equals(group.SelectedItem, "正文篇幅") && Find<StackPanel>("submissionRows").Children.OfType<Border>().Count() == 3,
                        "wrong active provider");
                    RenderProfilePage(pane, "length", "submissionCoverage", "submissionGroup", "btnSubmissionExport");
                    journal.RuleScript = "limit body_words 100\nchecks configured";
                    var updated = SubmissionReport.Refresh(report.Captured, file, sample, CancellationToken.None, journal, false, report);
                    pane.DisplaySubmission(updated, "length");
                    CheckBackup(group.SelectedIndex == 0 && !updated.SameProfile(report) &&
                        updated.Groups.Single(g => g.Provider.Id == "length.body").Rows.All(r => r.Level == SubmissionLevel.Info),
                        "changed limits reused a prior threshold");
                }
                finally { pane.Shutdown(); }
                return Task.CompletedTask;
            });
        }
    }
}

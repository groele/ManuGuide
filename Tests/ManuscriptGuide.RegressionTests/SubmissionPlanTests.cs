using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionPlanTests()
        {
            const string example = "# guide\r\n  article  case_report # type\nstudy humans unknown\r" +
                "study publication yes\nfile captions 1 1 # separate\nfile supplement 0 4\r\n" +
                "file response 1 1\nsection \"SECRET\" [\"Methods\"]\nrequire funding\nchecks configured";
            Run("Plan editor preserves mixed journal comments and unrelated sections", () =>
            {
                var form = new SubmissionPolicyForm(example);
                AssertEqual(example, form.EditedSource(), "plan rewritten");
                AssertEqual(example, new ManuscriptProfileForm(example).EditedSource(), "profile rewritten");
                AssertTrue(form.Plan.Study.IsExpanded && form.Plan.Materials.IsExpanded &&
                    !new SubmissionPolicyForm("require data").Plan.Materials.IsExpanded, "wrong expanded state");
                form.Plan.Choices["article"].SelectedValue = "research";
                form.Plan.Choices["humans"].SelectedValue = "";
                form.Plan.Choices["animals"].SelectedValue = "no";
                form.Plan.Bounds["supplement"].Min.Text = "2";
                form.Plan.Bounds["response"].Min.Text = form.Plan.Bounds["response"].Max.Text = "";
                var output = form.EditedSource();
                JournalScriptCompiler.CompilePlan(output, false, out var next);
                AssertTrue(output.Contains("  article research # type") && output.Contains("# separate") &&
                    next.ArticleType == "research" && !next.StudyFactors.ContainsKey("humans") &&
                    next.StudyFactors["animals"] == "no" && next.StudyFactors["publication"] == "yes" &&
                    next.FileRules[PackageRole.Supplement].Min == 2 && !next.FileRules.ContainsKey(PackageRole.Response) &&
                    next.RequireFunding && next.Sections.Count == 1 && next.ConfiguredOnly, "lost a sibling setting");
            });
            Run("Narrow plan fields have accessible labels and reject partially entered ranges", () =>
            {
                var form = new SubmissionPolicyForm(example);
                form.Measure(new Size(290, double.PositiveInfinity));
                form.Arrange(new Rect(0, 0, 290, form.DesiredSize.Height));
                form.UpdateLayout();
                var plan = form.Plan;
                foreach (var section in new[] { plan.Study, plan.Materials })
                {
                    var label = (TextBlock)section.Header;
                    AssertTrue(label.Foreground == plan.FindResource("PaneText") &&
                        ((StackPanel)section.Content).Children.OfType<TextBlock>().All(x => x.Foreground == label.Foreground),
                        "plan text lost the Office theme inside the expander");
                }
                foreach (var field in plan.Choices.Values.Cast<Control>().Concat(plan.Bounds.Values.SelectMany(p => new[] { p.Min, p.Max })))
                {
                    double left = field.TranslatePoint(new Point(0, 0), form).X;
                    AssertTrue(field.ActualWidth >= 42 && left >= 0 && left + field.ActualWidth <= 290 &&
                        !string.IsNullOrWhiteSpace(AutomationProperties.GetName(field)), "field clipped or unnamed");
                }
                plan.Bounds["response"].Max.Text = "";
                try { form.EditedSource(); throw new Exception("accepted one bound"); }
                catch (InvalidDataException err) { AssertTrue(err.Message.Contains("回复信"), "missing field context"); }
                plan.Bounds["response"].Max.Text = "1";
                AssertEqual(example, form.EditedSource(), "failed edit mutated source");
            });
            Run("Study and attachment rules require 3.7 even when disabled", () =>
            {
                foreach (string source in new[] { "article review", "study data unknown", "file captions 0 1", example })
                {
                    var journal = new JournalStandard { Name = "PRIVATE", RuleScript = source, ScriptEnabled = true };
                    var info = JournalPreflight.Inspect(journal);
                    AssertTrue(info.Compatibility == "3.7+" && info.ActiveRules == 0 && info.Requirements > 0 &&
                        !info.Details.Contains("SECRET"), "wrong compatibility");
                    journal.ScriptEnabled = false;
                    info = JournalPreflight.Inspect(journal);
                    AssertTrue(info.Compatibility == "3.7+" && info.Requirements == 0 &&
                        !journal.PolicyForSubmission().NeedsSubmission37, "disabled plan was applied");
                }
            });
            Run("Combined submission keeps missing evidence distinct from pending items and protects labels", () =>
            {
                var journal = new JournalStandard { Name = "PRIVATE", RuleScript = example, ScriptEnabled = true };
                var rows = new System.Collections.Generic.List<PackageFinding>();
                SubmissionPackage.AppendMain(rows, "Introduction\nA short result.\nResults\n[REF]", "主稿 #1", journal, CancellationToken.None);
                var result = new PackageResult(1, 1, rows);
                AssertTrue(result.UnknownCount > 0 && result.ReviewCount > 0 && !result.Complete &&
                    rows.Any(row => row.Title.Contains("投稿核验范围")) && rows.Any(row => row.Title.Contains("资助信息")) &&
                    !result.ToHtml().Contains("SECRET") && !result.ToText().Contains("PRIVATE") &&
                    !result.ToText().Contains("short result"), "incomplete or unredacted submission");
            });
        }
    }
}

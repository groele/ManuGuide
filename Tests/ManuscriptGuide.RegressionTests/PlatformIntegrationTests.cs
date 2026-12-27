using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunPlatformIntegrationTests()
        {
            Run("Submission object batches yield, resume exactly once and preserve a late link", () =>
            {
                var batch = new SubmissionHost.ObjectBatch("行内对象");
                var rows = new List<SubmissionCheck>();
                int scanned = 0, pauses = 0;
                while (!batch.Step(rows, () => 19, index =>
                {
                    AssertTrue(index == ++scanned, "skipped or repeated object");
                    return index == 18 ? SubmissionHost.ObjectKind.Linked : SubmissionHost.ObjectKind.Other;
                }, CancellationToken.None))
                {
                    pauses++;
                    AssertTrue(rows.Count == 0 && pauses <= 19, "premature or unbounded results");
                }
                AssertTrue(pauses >= 2 && scanned == 19 && rows.Single().Level == SubmissionLevel.Attention, "late linked item");
            });
            Run("Object snapshot rejects changes to an earlier collection while the second yields", () =>
            {
                var batch = new SubmissionHost.ObjectBatch("行内对象");
                var rows = new List<SubmissionCheck>();
                AssertTrue(!batch.MatchesCount(() => 5), "unfinished group was reused");
                while (!batch.Step(rows, () => 5, i => SubmissionHost.ObjectKind.Other, CancellationToken.None)) { }
                AssertTrue(batch.MatchesCount(() => 5) && !batch.MatchesCount(() => 6) &&
                    !batch.MatchesCount(() => { throw new InvalidOperationException(); }), "invalid object count");
            });
            Run("Submission object count changes and failed reads remain unknown, cancellation escapes", () =>
            {
                var rows = new List<SubmissionCheck>();
                var batch = new SubmissionHost.ObjectBatch("行内对象");
                AssertTrue(!batch.Step(rows, () => 12, i => SubmissionHost.ObjectKind.Other, CancellationToken.None), "no yield");
                AssertTrue(batch.Step(rows, () => 13, i => { throw new Exception(); }, CancellationToken.None) &&
                    rows.Single().Level == SubmissionLevel.Unknown, "changed collection became clean");
                rows.Clear();
                batch = new SubmissionHost.ObjectBatch("浮动对象");
                AssertTrue(batch.Step(rows, () => 12, i => { throw new InvalidOperationException(); }, CancellationToken.None) &&
                    rows.Single().Level == SubmissionLevel.Unknown, "unavailable read became clean");
                var stop = new CancellationToken(true);
                try
                {
                    new SubmissionHost.ObjectBatch("x").Step(rows, () => 9, i => SubmissionHost.ObjectKind.Other, stop);
                    throw new Exception("cancel ignored");
                }
                catch (OperationCanceledException) { }
                try { SubmissionBlind.InspectBlindText("text", stop); throw new Exception("blind cancel ignored"); }
                catch (OperationCanceledException) { }
            });
            RunBackupTest("Package and version windows use isolated inputs and render at desktop dialog widths", root =>
            {
                string Local(string name, string text)
                {
                    string file = Path.Combine(root, name + ".txt");
                    File.WriteAllText(file, text);
                    return file;
                }
                var main = Local("主稿", "We measured the film (Fig. 1) and the substrate (Fig. 2).\r\nSee Fig. S1.");
                var caps = Local("独立图注", "Figure 1. Film stability.");
                var extra = Local("补充材料", "Figure S1. Calibration.");
                var view = new PackageAuditDialog { Background = SystemColors.WindowBrush };
                AssertTrue(view.Add(PackageRole.Main, new[] { main }) && view.Add(PackageRole.Captions, new[] { caps })
                    && view.Add(PackageRole.Supplement, new[] { extra }) && !view.Add(PackageRole.Response, new[] { main }),
                    "duplicate or invalid package");
                var result = PackageAudit.Run(new[] { new PackageInput(PackageRole.Main, main),
                    new PackageInput(PackageRole.Captions, caps), new PackageInput(PackageRole.Supplement, extra) }, CancellationToken.None);
                AssertTrue(result.ReadCount == 3 && result.ReviewCount > 0 && !result.ToHtml().Contains(root), "cross-file omission");
                view.ShowResult(result);
                var current = JournalFileSample();
                current.Name = "研究论文";
                current.Rules.Single().Note = "统一为美式拼写";
                current.ScriptEnabled = true;
                current.RuleScript = "limit body_words 4500\nrequire data";
                var updated = current.Copy();
                updated.RuleScript = "limit body_words 3500\nrequire data\nrequire funding";
                updated.Formats["正文"]["FontSize"] = 12;
                var compare = new JournalRevisionDialog(RevisionSettings(current), current, updated, root)
                    { Background = SystemColors.WindowBrush };
                foreach (var item in new FrameworkElement[] { view, compare })
                {
                    System.Windows.Documents.TextElement.SetFontSize(item, 13);
                    System.Windows.Documents.TextElement.SetFontFamily(item, new FontFamily("Microsoft YaHei UI"));
                    item.Measure(new Size(514, 480));
                    item.Arrange(new Rect(0, 0, 514, 480));
                    item.UpdateLayout();
                    AssertTrue(item.DesiredSize.Width <= 514, "narrow dialog overflow");
                }
                RenderProfileElement(new System.Windows.Controls.Border { Background = SystemColors.WindowBrush, Child = view }, 676, 550, "package-form");
                RenderProfileElement(new System.Windows.Controls.Border { Background = SystemColors.WindowBrush, Child = compare }, 624, 508, "revision-form");
                return Task.CompletedTask;
            });
        }
    }
}

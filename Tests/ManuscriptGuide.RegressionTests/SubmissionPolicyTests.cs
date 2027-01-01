using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private const string AllLimits = "limit abstract_words 3\nlimit abstract_han 100\nlimit keywords_min 3\n" +
            "limit keywords_max 6\nrequire data\nrequire contributions\nrequire interests\nrequire funding";

        private static void RunSubmissionPolicyTests()
        {
            Run("Submission limits compile separately and report malformed policy lines", () =>
            {
                var rows = JournalScriptCompiler.CompilePlan(AllLimits + "\nrule \"实验\" \"afm\" -> upper fix",
                    false, out var policy);
                AssertTrue(rows.Count == 1 && !rows[0].AllowFix && rows[0].ScriptLine == 9 &&
                    policy.AbstractWords == 3 && policy.AbstractHan == 100 && policy.KeywordsMin == 3 &&
                    policy.KeywordsMax == 6 && policy.RequireData && policy.RequireInterests &&
                    policy.RequireContributions && policy.RequireFunding && policy.Entries.Count == 8, "policy compilation");
                foreach (string invalid in new[] { "require data", "require unknown", "limit keywords_min 8",
                    "limit keywords_max 5", "limit abstract_han -3", "limit abstract_words 0",
                    "limit keywords_max 101", "require funding fix", "require interests 1", "limit abstract_words 1e2",
                    "limit abstract_han 10001", "limit unknown 10", "limit abstract_words 55 words" })
                {
                    try
                    {
                        JournalScriptCompiler.Compile("require data\nlimit keywords_max 7\n" + invalid, true);
                        throw new Exception("accepted " + invalid);
                    }
                    catch (InvalidDataException ex) { AssertEqual(3, (int)ex.Data["ScriptLine"], "policy line"); }
                }
            });

            Run("Scope options round trip without touching custom lines, limits or consent", () =>
            {
                const string original = "scope  exclude_methods # note\r\nlimit body_words 6000\nrequire data";
                var form = new SubmissionPolicyForm(original);
                AssertEqual(original, form.EditedSource(), "changed original spelling");
                var scopes = form.Children.OfType<CheckBox>().ToList();
                AssertTrue(scopes.Count == 2 && scopes[0].IsChecked == true && scopes[1].IsChecked == false, "scope initial values");
                scopes[0].IsChecked = false;
                scopes[1].IsChecked = true;
                var submitted = form.EditedSource();
                var rules = JournalScriptCompiler.CompilePlan(submitted, true, out var policy);
                AssertTrue(submitted.StartsWith("# note\r\nlimit body_words 6000\nrequire data") && rules.Count == 0 &&
                    policy.IncludeCaptions && !policy.ExcludeMethods && policy.BodyWords == 6000 && policy.RequireData, "scope rewrite");
                foreach (string invalid in new[] { "scope include_captions", "scope unknown", "scope exclude_methods fix", "scope table" })
                {
                    try { JournalScriptCompiler.Compile("scope include_captions\n" + invalid, false); throw new Exception("invalid scope accepted"); }
                    catch (InvalidDataException e) { AssertEqual(2, (int)e.Data["ScriptLine"], "scope line diagnostic"); }
                }
            });
            Run("Submission form updates only the intended directives and keeps mixed newlines and comments", () =>
            {
                const string source = "# unchanged\r\nrule \"ab\" \"afm\" -> upper fix\n" +
                    "  limit  abstract_words  250 # keep this\rrequire funding # my fund\nrequire data";
                var form = new SubmissionPolicyForm(source);
                AssertEqual(source, form.EditedSource(), "no-op altered spelling or consent");
                var fields = form.Children.OfType<DockPanel>().SelectMany(p => p.Children.OfType<TextBox>()).ToList();
                var checks = form.Children.OfType<System.Windows.Controls.Primitives.UniformGrid>()
                    .SelectMany(p => p.Children.OfType<CheckBox>()).ToList();
                AssertTrue(fields.Count == 6 && fields[0].Text == "250" && checks.Count == 4, "missing controls");
                fields[0].Text = "230";
                fields[2].Text = "3";
                fields[3].Text = "5";
                checks[3].IsChecked = false;
                string revised = form.EditedSource();
                AssertTrue(revised.StartsWith("# unchanged\r\nrule \"ab\" \"afm\" -> upper fix\n" +
                    "  limit abstract_words 230 # keep this\r# my fund\nrequire data") &&
                    !revised.Contains("require funding") && revised.Contains("limit keywords_min 3"), "damaged comments");
                fields[4].Text = "4500";
                fields[5].Text = "8000";
                JournalScriptCompiler.CompilePlan(form.EditedSource(), false, out var length);
                AssertTrue(length.BodyWords == 4500 && length.BodyHan == 8000 && length.KeywordsMin == 3,
                    "length limits damaged existing requirements");
                if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                {
                    var host = new Border { Background = SystemColors.WindowBrush, Child = form };
                    host.Measure(new Size(392, 476));
                    host.Arrange(new Rect(0, 0, 392, 476));
                    host.UpdateLayout();
                    var preview = new RenderTargetBitmap(392, 476, 96, 96, PixelFormats.Pbgra32);
                    preview.Render(host);
                    var encoder = new PngBitmapEncoder();
                    encoder.Frames.Add(BitmapFrame.Create(preview));
                    using (var stream = File.Create("work/policy-form.png")) encoder.Save(stream);
                }
                fields[2].Text = "6";
                try { form.EditedSource(); throw new Exception("invalid range accepted"); }
                catch (InvalidDataException ex) { AssertTrue(ex.Message.Contains("关键词"), "missing field name"); }
            });

            RunBackupTest("Submission-only journal persists and never creates editable diagnostics", root =>
            {
                var journal = new JournalStandard { Name = "投稿要求", RuleScript = AllLimits, ScriptEnabled = true };
                string path = Path.Combine(root, "policy.json");
                JournalFile.Write(path, journal);
                var copy = JournalFile.Read(path);
                CheckBackup(copy.PolicyForSubmission().KeywordsMin == 3 && copy.ScriptEnabled && !copy.ScriptAllowFix &&
                    JournalStandards.Effective(copy).Rules.Count == 0 && copy.Rules.Count == 0, "phantom generated correction");
                var report = SubmissionReport.Create(DateTime.Now, new List<SubmissionCheck>(), SubmissionSample,
                    CancellationToken.None, copy, false);
                CheckBackup(report.Groups[1].Rows.Count(r => r.Level == SubmissionLevel.Attention) >= 4 &&
                    report.ToHtml().Contains("8 项要求"), "policy ignored");
                copy.ScriptEnabled = false;
                CheckBackup(copy.PolicyForSubmission().Entries.Count == 0, "disabled policy leaked");
                copy.ScriptEnabled = true;
                copy.RuleScript = "limit keywords_max 8";
                CheckBackup(copy.PolicyForSubmission().KeywordsMin == 0 && copy.PolicyForSubmission().KeywordsMax == 8,
                    "edited policy did not invalidate cache");
                return Task.CompletedTask;
            });

            Run("Submission snapshot rejects identity, policy and same-length text drift and hides profile names in blind exports", () =>
            {
                var journal = new JournalStandard { Name = "<PRIVATE_PROFILE>", ScriptEnabled = true, RuleScript = AllLimits };
                string text = "Author: PRIVATE_AUTHOR\rabc@example.org\r" + SubmissionSample;
                var file = new List<SubmissionCheck>();
                SubmissionReport Create(string input, bool blind = false) =>
                    SubmissionReport.Create(DateTime.Now, file, input, CancellationToken.None, journal, blind);
                var report = Create(text);
                AssertTrue(report.SameSnapshot(Create(text)) && !report.SameSnapshot(Create(text.Replace("optical","thermal"))) &&
                    report.ToHtml().Contains("&lt;PRIVATE_PROFILE&gt;"), "text changed or journal markup unescaped");
                var blindReport = Create(text, true);
                string html = blindReport.ToHtml();
                AssertTrue(!report.SameSnapshot(blindReport) && !html.Contains("PRIVATE") && !html.Contains("abc@example") &&
                    html.Contains("双盲核验") && blindReport.Groups.Count == 5, "identity disclosure in report");
                journal.RuleScript += "\n# harmless";
                AssertTrue(report.SameSnapshot(Create(text)), "trivia changed policy");
                journal.RuleScript = "limit abstract_words 100";
                AssertTrue(!report.SameSnapshot(Create(text)), "requirement changes were ignored");
                journal.RuleScript = AllLimits;
                journal.Id = Guid.NewGuid().ToString("N");
                AssertTrue(!report.SameSnapshot(Create(text)), "another profile reused an old result");
            });
        }
    }
}

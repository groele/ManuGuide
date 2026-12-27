using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private const string ReviewExample = "Review of film optics\r1. Introduction\r" +
            "Early work (Miller, 2019; Clark, 2020) motivates this review.\r" +
            "2. Conclusions\rThe response depends on thickness.\rReferences\r" +
            "Miller, J. (2019). First article.\rTaylor, R. (2021). Other article.\r";

        private static void RunManuscriptProfileTests()
        {
            Run("Manuscript profile grammar validates aliases, limits, ordering and line diagnostics", () =>
            {
                string chapter = "section \"引言\" [\"Introduction\"]";
                foreach (var item in new[] { "sections ordered", "citations wrong", "checks all", "section \"\"",
                    "section \"再引言\" [\"INTRODUCTION:\"]", "section \"A|B\"", "section \"x\" [\"x\"]",
                    "section \"A\" [\"a2\", \"a3\", \"a4\", \"a5\", \"a6\", \"a7\", \"a8\", \"a9\", \"a10\"]",
                    "section \"a\\u200bb\"", "section \"bad\\u0000line\"", "section \"test\" trailing", "section \"x\" []" })
                {
                    try { JournalScriptCompiler.Compile(chapter + "\n" + item, false); throw new Exception("accepted " + item); }
                    catch (InvalidDataException ex) { AssertEqual(2, (int)ex.Data["ScriptLine"], "missing diagnostic"); }
                }
                var lines = Enumerable.Range(1, 25).Select(n => "section \"Part " + n + "\"");
                try { JournalScriptCompiler.Compile(string.Join("\r", lines), false); throw new Exception("accepted 25 sections"); }
                catch (InvalidDataException ex) { AssertEqual(25, (int)ex.Data["ScriptLine"], "section budget"); }
            });
            Run("Profile and submission forms edit disjoint directives, preserve quoted comments, and round-trip order", () =>
            {
                string initial = "# project\r\nrule \"Term\" \"afm\" -> upper fix\n" +
                    "  section \"A#1\" [\"Intro\"] # note\rsection \"B\" # next\r\nsections ordered\n" +
                    "limit abstract_words 250\nrequire data\ncitations numbered";
                var form = new ManuscriptProfileForm(initial);
                AssertEqual(initial, form.EditedSource(), "profile form changed unedited lines");
                AssertEqual(initial, new SubmissionPolicyForm(initial).EditedSource(), "limits form erased profile");
                form.Headings.Text = "B | Body\r\nC#2 | C section\r\nD | Final";
                form.Citations.SelectedIndex = 2;
                form.Configured.IsChecked = true;
                string edited = form.EditedSource();
                var rules = JournalScriptCompiler.CompilePlan(edited, false, out var policy);
                AssertTrue(edited.Contains("section \"B\" [\"Body\"] # note") && edited.Contains("# next") &&
                    policy.Sections.Select(s => s.Name).SequenceEqual(new[] { "B", "C#2", "D" }) &&
                    policy.AbstractWords == 250 && policy.RequireData && policy.Citations == CitationMode.AuthorYear &&
                    policy.OrderedSections && policy.ConfiguredOnly && rules.Count == 1 && !rules[0].AllowFix,
                    "edited form damaged a comment, format or repair permission");
                form.Headings.Text = "";
                form.Ordered.IsChecked = false;
                form.Citations.SelectedIndex = 0;
                form.Configured.IsChecked = false;
                JournalScriptCompiler.CompilePlan(form.EditedSource(), false, out var cleared);
                AssertTrue(cleared.Sections.Count == 0 && cleared.Entries.Count == 2 && cleared.RequireData,
                    "clearing the profile removed the journal requirements");
            });
            Run("Disabled templates restore numbered defaults and aliases participate in refresh and blind export", () =>
            {
                var journal = new JournalStandard { Name = "PRIVATE_GROUP", ScriptEnabled = true, RuleScript =
                    "section \"PRIVATE_CHAPTER\" [\"Introduction\"]\nchecks configured\ncitations author_year" };
                SubmissionReport Refresh(SubmissionReport prior, bool blind = false) =>
                    SubmissionReport.Refresh(DateTime.Now, new List<SubmissionCheck>(), ReviewExample,
                        CancellationToken.None, journal, blind, prior);
                var first = Refresh(null);
                AssertTrue(first.Groups.Count == 5 && first.Groups[1].Rows[0].Level == SubmissionLevel.Info &&
                    first.Groups[4].Name == "作者年份引文" && first.Groups[4].Rows.Count(r => r.Level == SubmissionLevel.Review) == 2,
                    "provider selection or author-year audit incorrect");
                var html = Refresh(first, true).ToHtml();
                AssertTrue(!html.Contains("PRIVATE") && !html.Contains("Clark") && !html.Contains("Taylor") &&
                    html.Contains("必需章节 1"), "identity leaked in HTML");
                journal.RuleScript = journal.RuleScript.Replace("Introduction", "Background");
                var updated = Refresh(first);
                AssertTrue(updated.ReusedGroups == 3 && ReferenceEquals(first.Groups[3], updated.Groups[3]) && ReferenceEquals(first.Groups[2], updated.Groups[2]) &&
                    ReferenceEquals(first.Groups[4], updated.Groups[4]) && !ReferenceEquals(first.Groups[1], updated.Groups[1]) &&
                    !updated.SameProfile(first) &&
                    updated.Groups[1].Rows[0].Level == SubmissionLevel.Attention, "alias-only change missed");
                journal.RuleScript = "citations manual\nchecks configured\nrequire funding";
                var manual = Refresh(updated);
                AssertTrue(manual.Groups.Last().Rows.Single().Level == SubmissionLevel.Unknown &&
                    manual.Groups[1].Rows.Any(r => r.Title == "资助信息" && r.Level == SubmissionLevel.Attention) &&
                    !manual.Groups[1].Rows.Any(r => r.Title == "摘要"), "manual mode or missing configured item");
                journal.ScriptEnabled = false;
                var standard = Refresh(manual);
                AssertTrue(standard.Groups.Count == 4 && standard.Groups.Last().Name == "参考文献编号" &&
                    standard.Groups[1].Rows.Any(r => r.Title == "摘要"), "defaults not restored");
            });
            RunBackupTest("All profile copies survive journal exchange with no script repair permissions", root =>
            {
                int i = 0;
                foreach (var template in ManuscriptProfile.Choices)
                {
                    var journal = new JournalStandard { Name = template.Title,
                        ScriptEnabled = template.Source.Length > 0, RuleScript = template.Source };
                    var source = new ManuscriptProfileForm(template.Source);
                    CheckBackup(source.EditedSource() == template.Source, "unexpected template mutation " + template.Title);
                    string path = Path.Combine(root, "profile-" + i++ + ".json");
                    JournalFile.Write(path, journal);
                    if (journal.ScriptEnabled && Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" &&
                        Directory.Exists("work"))
                    {
                        Directory.CreateDirectory("work/templates26");
                        File.Copy(path, $"work/templates26/{i - 1:00}-{template.Title}.json", true);
                    }
                    var loaded = JournalFile.Read(path);
                    var copy = JournalStandards.ImportCopy(new PluginSettings(), loaded);
                    CheckBackup(!copy.ScriptAllowFix && copy.Id != journal.Id && copy.RuleScript == template.Source &&
                        copy.PolicyForSubmission().Signature == journal.PolicyForSubmission().Signature &&
                        JournalStandards.Effective(copy).Rules.Count == 0, "template import or write permission");
                }
                return Task.CompletedTask;
            });
            RunBackupTest("Journal template picker creates independent active plans and presents four readable widths", root =>
            {
                using (SettingsManager.UseIsolatedFile(Path.Combine(root, "template.json")))
                {
                    var pane = new TaskPaneWPFControl(null, _ => { });
                    try
                    {
                        T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        void Click(string name) => Find<Button>(name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        Click("btnJournal");
                        Click("btnNewJournal");
                        var picker = Find<ComboBox>("journalTemplate");
                        picker.SelectedIndex = 3;
                        var editorName = Find<TextBox>("journalName");
                        CheckBackup(editorName.Text == ManuscriptProfile.Choices[3].Title, "template title not initialized");
                        editorName.Text = "光学综述 · 初稿";
                        picker.SelectedIndex = 4;
                        picker.SelectedIndex = 3;
                        CheckBackup(editorName.Text == "光学综述 · 初稿", "personal label overwritten");
                        RenderProfilePage(pane, "templates", "journalTemplate", "journalName", "btnSaveJournalName");
                        Click("btnSaveJournalName");
                        var journal = JournalStandards.Active(SettingsManager.Current);
                        CheckBackup(journal?.RuleScript == ManuscriptProfile.Choices[3].Source && journal.ScriptEnabled &&
                            !journal.ScriptAllowFix && Find<Button>("btnJournalAudit").Visibility == Visibility.Visible &&
                            Find<ListBox>("journalTabs").SelectedIndex == 2 && !Find<Button>("btnScanJournal").IsEnabled,
                            "template not activated or treated as a text correction");
                        Find<Border>("borderToast").Visibility = Visibility.Collapsed;
                        RenderProfilePage(pane, "profile-script", "btnManuscriptProfile", "btnSubmissionPolicy", "journalScriptSource");
                        var report = SubmissionReport.Create(new DateTime(2026, 12, 27, 11, 0, 0), new List<SubmissionCheck>(),
                            ReviewExample, CancellationToken.None, journal, false);
                        Click("btnSubmission");
                        pane.DisplaySubmission(report, "profile-article");
                        var group = Find<ComboBox>("submissionGroup");
                        group.SelectedIndex = 2;
                        RenderProfilePage(pane, "sections", "submissionGroup", "btnSubmissionExport");
                        group.SelectedIndex = 5;
                        RenderProfilePage(pane, "author-year", "submissionGroup", "btnSubmissionExport");
                        if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                        {
                            var host = new Border { Background = SystemColors.WindowBrush,
                                Child = new ManuscriptProfileForm(ManuscriptProfile.Choices[1].Source) };
                            RenderProfileElement(host, 454, 492, "profile-form");
                            File.WriteAllText("work/profile-report.html", report.ToHtml());
                            JournalFile.Write("work/review-profile.json", journal);
                        }
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });
        }

        private static void RunProfileWordTests()
        {
            RunBackupTest("Word author-year profile locates a real heading and exports only summary evidence", async root =>
            {
                using (SettingsManager.UseIsolatedFile(Path.Combine(root, "review-profile.json")))
                {
                    var seed = SettingsManager.CreateReadSnapshot();
                    var journal = new JournalStandard { Name = "光学综述 · 初稿",
                        RuleScript = ManuscriptProfile.Choices[3].Source, ScriptEnabled = true };
                    seed.JournalStandards.Add(journal);
                    seed.ActiveJournalId = journal.Id;
                    CheckBackup(SettingsManager.TrySave(seed, out _), "could not activate review profile");
                    var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                    Word.Document doc = null;
                    TaskPaneWPFControl pane = null;
                    try
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        doc.Content.Text = ReviewExample;
                        string original = doc.Content.Text;
                        var messages = new List<string>();
                        pane = new TaskPaneWPFControl(word, messages.Add);
                        CheckBackup(await pane.RunSubmissionAsync() && pane.TryLocateSubmission("2. Conclusions") &&
                            word.Selection.Text == "2. Conclusions", "review location failed " + string.Join(" ", messages));
                        var queue = (Button)pane.FindName("btnSubmissionQueue");
                        queue.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        ((TextBox)pane.FindName("submissionFind")).Text = "未匹配";
                        var boxes = ((StackPanel)pane.FindName("submissionRows")).Children.OfType<Border>()
                            .Where(b => b.Visibility == Visibility.Visible).ToList();
                        CheckBackup(boxes.Count == 1, "real review filter hid the wrong row");
                        var mark = QueueMark(boxes.Single());
                        mark.IsChecked = true;
                        mark.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                        CheckBackup(await pane.RunSubmissionAsync() && mark.IsChecked == true &&
                            ((TextBlock)pane.FindName("submissionProgress")).Text.Contains("已看 1/") &&
                            word.Selection.Text == "2. Conclusions" && doc.Content.Text == original, "review progress lost or wrote to Word");
                        string path = Path.Combine(root, "summary.html");
                        CheckBackup(await pane.ExportCurrentSubmissionAsync(path), "review export failed " + string.Join(" ", messages));
                        string html = File.ReadAllText(path);
                        CheckBackup(html.Contains("稿件章节") && html.Contains("作者年份引文") &&
                            html.Contains("正文引文未匹配文末条目") && html.Contains("文末条目未见正文作者年份引用") &&
                            !html.Contains("已核看") && !html.Contains("Miller") && !html.Contains("Clark") &&
                            !html.Contains("Taylor") && doc.Content.Text == original, "unexpected review content or edit");
                        if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                        {
                            File.Copy(path, "work/profile-report.html", true);
                            File.WriteAllText("work/review-sample.txt", ReviewExample.Replace("\r", "\r\n"), new System.Text.UTF8Encoding(false));
                        }
                    }
                    finally
                    {
                        pane?.Shutdown();
                        try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                        finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    }
                }
            });
        }

        private static void RenderProfilePage(TaskPaneWPFControl pane, string key, params string[] ids)
        {
            foreach (int width in new[] { 280, 320, 376, 460 })
            {
                RenderProfileElement(pane, width, 780, key + "-" + width);
                foreach (var name in ids)
                {
                    var element = (FrameworkElement)pane.FindName(name);
                    var point = element.TranslatePoint(new Point(), pane);
                    CheckBackup(element.ActualWidth > 38 && point.X >= -1 && point.X + element.ActualWidth <= width + 1 &&
                        point.Y >= 0 && point.Y + element.ActualHeight <= 781, "clipped " + name + " at " + width);
                }
            }
        }

        private static void RenderProfileElement(FrameworkElement element, int width, int height, string key)
        {
            element.Measure(new Size(width, height));
            element.Arrange(new Rect(0, 0, width, height));
            element.UpdateLayout();
            if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") != "1" || !Directory.Exists("work")) return;
            var image = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
            image.Render(element);
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(image));
            using (var stream = File.Create("work/" + key + ".png")) encoder.Save(stream);
        }
    }
}

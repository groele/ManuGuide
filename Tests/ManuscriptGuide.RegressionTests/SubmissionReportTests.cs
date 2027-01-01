using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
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
        private const string SubmissionSample = "Layered materials\rAbstract\rWe measure the optical response of a thin film.\r" +
            "Keywords: optics, layers\rIntroduction\rSee [1, 2].\rData availability\rData are included.\r" +
            "References\r[1] First entry\r[3] Other entry\r";

        private static void RunSubmissionTests()
        {
            RunSubmissionQueueTests();
            RunSubmissionPolicyTests();
            RunSubmissionSectionsTests();
            RunSubmissionLengthTests();
            RunSubmissionCatalogTests();
            RunSubmissionAuthorYearTests();
            RunManuscriptProfileTests();
            RunSubmissionHostTests();
            RunSubmissionStructureTests();
            RegisterSubmissionReferenceTests();
            Run("Submission report isolates unreadable content and escapes offline output without source or anchors", () =>
            {
                var hostRows = new List<SubmissionCheck>
                {
                    new SubmissionCheck(SubmissionLevel.Attention, "<img src=x>", "A & B <script>alert(1)</script>", "private-anchor"),
                    new SubmissionCheck(SubmissionLevel.Review, "test", "detail", "invalid\ranchor")
                };
                var report = SubmissionReport.Build(DateTime.Now, hostRows, null, CancellationToken.None);
                hostRows.Clear();
                var html = report.ToHtml();
                AssertTrue(report.Pending == 5 && report.Groups.Count == 4 &&
                    report.Groups[0].Rows[1].Target == null && html.Contains("未核验 3") &&
                    !html.Contains("<img") && !html.Contains("<script") && !html.Contains("private-anchor") &&
                    html.Contains("&lt;script&gt;") && html.Contains("default-src 'none'") &&
                    html.Contains("A &amp; B"), "unsafe or incomplete submission export");
                bool cancelled = false;
                try { SubmissionReport.Build(DateTime.Now, hostRows, SubmissionSample, new CancellationToken(true)); }
                catch (OperationCanceledException) { cancelled = true; }
                AssertTrue(cancelled && SubmissionReport.UniqueOffset("aaa", "aa") == -1 &&
                    SubmissionReport.UniqueOffset("a sample", "sample") == 2 &&
                    SubmissionReport.UniqueOffset("a sample", "SAMPLE") == -1, "cancel or ambiguous lookup");
            });
            Run("Submission refresh reuses only verified text groups, including exact UTF16 boundaries", () =>
            {
                var journal = new JournalStandard { Id = "A", Name = "Test" };
                var file = new List<SubmissionCheck> { new SubmissionCheck(SubmissionLevel.Info, "保存", "已保存") };
                SubmissionReport Check(string text, SubmissionReport old, bool blind = false) =>
                    SubmissionReport.Refresh(DateTime.Now, file, text, CancellationToken.None, journal, blind, old);
                string body = new string('x', 16383) + "\ud83d\ude00\r" + SubmissionSample;
                var first = Check(body, null);
                var second = Check(new string(body.ToCharArray()), first);
                AssertTrue(second.ReusedGroups > 0 && second.SameSnapshot(first) &&
                    !ReferenceEquals(second.Groups[0], first.Groups[0]), "stale Word group or missed a reusable provider");
                file[0] = new SubmissionCheck(SubmissionLevel.Review, "保存", "未保存");
                var dirty = Check(body, first);
                AssertTrue(dirty.ReusedGroups > 0 && !dirty.SameSnapshot(first) && dirty.Compare(first).Updated == 1,
                    "fresh file status was skipped");
                var broken = Check(body + "\ud800", null);
                AssertTrue(Check(body + "\ud801", broken).ReusedGroups == 0 &&
                    !broken.SameSnapshot(Check(body + "\ud801", null)), "lossy Unicode fallback");
                AssertTrue(Check(body.Replace("optical", "thermal"), first).ReusedGroups == 0 &&
                    Check(body, first, true).ReusedGroups == 0 && Check(null, first).ReusedGroups == 0,
                    "changed body, missing body or blind switch reused old checks");
                journal.RuleScript = "limit abstract_words 2";
                journal.ScriptEnabled = true;
                AssertTrue(Check(body, first).ReusedGroups == 0, "new policy reused old thresholds");
                var unknown = Check("Title\rAbstract\rExample\rIntroduction\r", null);
                var retry = Check("Title\rAbstract\rExample\rIntroduction\r", unknown);
                AssertTrue(unknown.Groups.Last().Rows.Any(r => r.Level == SubmissionLevel.Unknown) &&
                    !ReferenceEquals(unknown.Groups.Last(), retry.Groups.Last()), "unknown check was not retried");
                bool cancelled = false;
                try { SubmissionReport.Refresh(DateTime.Now, file, body, new CancellationToken(true), journal, false, first); }
                catch (OperationCanceledException) { cancelled = true; }
                AssertTrue(cancelled, "recheck ignored cancellation");
            });
            Run("Submission differences distinguish removed, updated and new checks without retaining stale targets", () =>
            {
                var rows = new List<SubmissionCheck> {
                    new SubmissionCheck(SubmissionLevel.Attention, "修订", "旧记录", "private"),
                    new SubmissionCheck(SubmissionLevel.Review, "重复", "A"),
                    new SubmissionCheck(SubmissionLevel.Review, "重复", "B") };
                var old = SubmissionReport.Build(DateTime.Now, rows, SubmissionSample, CancellationToken.None);
                rows.RemoveAt(0);
                rows.Reverse();
                rows[1] = new SubmissionCheck(SubmissionLevel.Info, "重复", "C");
                rows.Add(new SubmissionCheck(SubmissionLevel.Attention, "新增", "待核对"));
                var report = SubmissionReport.Build(DateTime.Now, rows, SubmissionSample, CancellationToken.None);
                var diff = report.Compare(old);
                AssertTrue(old.Pending == report.Pending + 1 && diff.Count == 3 && diff.Added == 1 && diff.Missing == 1 &&
                    diff.Updated == 1 && diff.Groups.Single().Rows.Last().Target == null &&
                    !report.ToHtml().Contains("旧记录") && report.Compare(report).Count == 0, "unsafe comparison");
            });
            RunBackupTest("Submission pane covers four widths, pending filter, navigation and missing Word host", async root =>
            {
                var pane = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    T Get<T>(string id) where T : FrameworkElement => (T)pane.FindName(id);
                    CheckBackup(!await pane.RunSubmissionAsync() && Get<Grid>("panelSubmission").Visibility == Visibility.Visible &&
                        !Get<Button>("btnSubmissionExport").IsEnabled, "empty report became available");
                    var rows = new List<SubmissionCheck>
                    {
                        new SubmissionCheck(SubmissionLevel.Info, "保存状态", "文档已保存。"),
                        new SubmissionCheck(SubmissionLevel.Attention, "正文未决修订", "仍有 2 处修订。请按期刊要求准备清稿或带修订稿。"),
                        new SubmissionCheck(SubmissionLevel.Review, "文档批注", "仍有 1 条批注。请确认是否随稿提交。")
                    };
                    var journal = new JournalStandard { Name = "材料物理 · 投稿稿", ScriptEnabled = true,
                        RuleScript = "limit abstract_words 250\nlimit keywords_min 3\nlimit keywords_max 6\nrequire data\nrequire interests" };
                    var report = SubmissionReport.Create(new DateTime(2026, 12, 27, 10, 30, 0), rows,
                        SubmissionSample, CancellationToken.None, journal, false);
                    pane.DisplaySubmission(report, "fixture");
                    var list = Get<StackPanel>("submissionRows");
                    var pending = Get<CheckBox>("submissionPending");
                    int count = list.Children.Count;
                    pending.IsChecked = true;
                    pending.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                    CheckBackup(count > list.Children.Count && list.Children.OfType<Border>().Count() == report.Pending &&
                        Get<Button>("btnSubmissionExport").IsEnabled, "pending view lost rows");
                    var sections = Get<ComboBox>("submissionGroup");
                    CheckBackup(sections.Items.Count == 5 && Get<TextBlock>("submissionProfile").Text.Contains("5 项要求"), "profile header");
                    sections.SelectedIndex = 1;
                    CheckBackup(list.Children.OfType<Border>().Count() == 2, "group leaked other sections");
                    sections.SelectedIndex = 0;
                    foreach (int width in new[] { 280, 320, 376, 460 })
                    {
                        pane.Measure(new Size(width, 780));
                        pane.Arrange(new Rect(0, 0, width, 780));
                        pane.UpdateLayout();
                        foreach (var name in new[] { "submissionScroll", "submissionPending", "btnSubmissionRun", "submissionBlind", "submissionGroup",
                            "btnSubmissionFigures", "btnSubmissionExport", "btnSubmissionReview" })
                        {
                            var c = Get<FrameworkElement>(name);
                            double x = c.TranslatePoint(new Point(), pane).X;
                            CheckBackup(c.ActualWidth > 46 && x >= 0 && x + c.ActualWidth <= width + 1,
                                "clipped control " + name + " at " + width);
                        }
                        if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") != "1" || !Directory.Exists("work")) continue;
                        var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                        image.Render(pane);
                        var encoder = new PngBitmapEncoder();
                        encoder.Frames.Add(BitmapFrame.Create(image));
                        using (var stream = File.Create("work/submission-" + width + ".png")) encoder.Save(stream);
                        File.WriteAllText("work/submission-demo.html", report.ToHtml());
                    }
                    var anchor = list.Children[0];
                    pane.DisplaySubmission(report, "fixture");
                    CheckBackup(ReferenceEquals(anchor, list.Children[0]), "identical refresh rebuilt WPF rows");
                    rows[1] = new SubmissionCheck(SubmissionLevel.Info, "正文未决修订", "正文有 0 处未决修订。");
                    rows[2] = new SubmissionCheck(SubmissionLevel.Attention, "文档批注", "Word 报告 2 条批注。请确认是否随稿提交。");
                    var updated = SubmissionReport.Refresh(report.Captured.AddMinutes(2), rows,
                        SubmissionSample.Replace("optics, layers", "optics, layers, films"),
                        CancellationToken.None, journal, false, report);
                    pane.DisplaySubmission(updated, "fixture");
                    var changes = Get<Button>("btnSubmissionChanges");
                    CheckBackup(changes.Visibility == Visibility.Visible && sections.Items.Count == 6, "change entry missing");
                    changes.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    CheckBackup(list.Children.OfType<Border>().Count() == updated.Compare(report).Count &&
                        pending.Visibility == Visibility.Collapsed && !pending.IsEnabled, "filter hid changes");
                    foreach (int width in new[] { 280, 320, 376, 460 })
                    {
                        pane.Measure(new Size(width, 780));
                        pane.Arrange(new Rect(0, 0, width, 780));
                        pane.UpdateLayout();
                        double left = changes.TranslatePoint(new Point(), pane).X;
                        CheckBackup(changes.ActualWidth > 46 && left >= 0 && left + changes.ActualWidth <= width + 1,
                            "changes action clipped at " + width);
                        if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") != "1" || !Directory.Exists("work")) continue;
                        var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                        image.Render(pane);
                        var encoder = new PngBitmapEncoder();
                        encoder.Frames.Add(BitmapFrame.Create(image));
                        using (var stream = File.Create("work/changes-" + width + ".png")) encoder.Save(stream);
                    }
                    changes.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    CheckBackup(sections.SelectedIndex == 0 && pending.IsChecked == true && pending.IsEnabled,
                        "returning from changes lost filter");
                    sections.SelectedIndex = 1;
                    var blind = SubmissionReport.Create(report.Captured, new List<SubmissionCheck> {
                        new SubmissionCheck(SubmissionLevel.Review, "文档作者属性", "请在投稿副本中核对文档属性和个人信息。") },
                        "Authors: Example\rcontact@example.org\rORCID: 0000-0000-0000-0000\r" + SubmissionSample,
                        CancellationToken.None, journal, true);
                    pane.DisplaySubmission(blind, "fixture");
                    CheckBackup(sections.SelectedIndex == 0 && changes.Visibility == Visibility.Collapsed,
                        "blind toggle silently hid new findings or exposed old differences");
                    sections.SelectedIndex = 2;
                    CheckBackup(sections.Items.Count == 6 && Get<CheckBox>("submissionBlind").IsChecked == true &&
                        list.Children.OfType<Border>().Count() >= 2, "missing blind review signals");
                    if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                    {
                        foreach (int width in new[] { 280, 320, 376, 460 })
                        {
                            pane.Measure(new Size(width, 780));
                            pane.Arrange(new Rect(0, 0, width, 780));
                            pane.UpdateLayout();
                            var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                            image.Render(pane);
                            var encoder = new PngBitmapEncoder();
                            encoder.Frames.Add(BitmapFrame.Create(image));
                            using (var stream = File.Create("work/blind-" + width + ".png")) encoder.Save(stream);
                        }
                    }
                    EventBus.TriggerReview(ReviewCommand.OpenReview);
                    CheckBackup(Get<Grid>("panelOverview").Visibility == Visibility.Visible &&
                        Get<Grid>("panelSubmission").Visibility == Visibility.Collapsed, "home overlay");
                }
                finally { pane.Shutdown(); }
            });
        }

        [DllImport("user32.dll", EntryPoint = "GetWindowThreadProcessId")]
        private static extern uint SubmissionWindowProcessId(IntPtr hwnd, out int pid);
    }
}

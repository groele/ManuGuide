using System;
using System.Collections.Generic;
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
        private static CheckBox QueueMark(Border border) =>
            ((DockPanel)((StackPanel)border.Child).Children[0]).Children.OfType<CheckBox>().Single();

        private static void RunSubmissionQueueTests()
        {
            RunBackupTest("Submission queue combines status, groups and text without persisting decisions or anchors", root =>
            {
                var pane = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                    void Click(string name) => Find<Button>(name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    void Toggle(CheckBox mark)
                    {
                        mark.IsChecked = !mark.IsChecked.GetValueOrDefault();
                        mark.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                    }
                    var files = new List<SubmissionCheck>
                    {
                        new SubmissionCheck(SubmissionLevel.Attention, "文档批注", "发现 2 条批注，请核对是否保留。", "PrivateAnchor"),
                        new SubmissionCheck(SubmissionLevel.Review, "文档批注", "请检查 PDF 副本中的批注。"),
                        new SubmissionCheck(SubmissionLevel.Unknown, "文档属性", "无法读取作者属性。"),
                        new SubmissionCheck(SubmissionLevel.Info, "保存状态", "文档已保存。")
                    };
                    var report = SubmissionReport.Build(DateTime.Now, files, SubmissionSample, CancellationToken.None);
                    string original = report.ToHtml();
                    var group = Find<ComboBox>("submissionGroup");
                    var state = Find<ComboBox>("submissionState");
                    var search = Find<TextBox>("submissionFind");
                    var progress = Find<TextBlock>("submissionProgress");
                    var stack = Find<StackPanel>("submissionRows");
                    List<Border> Visible() => stack.Children.OfType<Border>().Where(b => b.Visibility == Visibility.Visible).ToList();
                    Click("btnSubmission");
                    pane.DisplaySubmission(report, "queue");
                    Click("btnSubmissionQueue");
                    CheckBackup(Visible().Count == report.Pending && Find<CheckBox>("submissionPending").Visibility == Visibility.Collapsed,
                        "queue must contain all non-information rows");
                    var first = Visible()[0];
                    var box = QueueMark(first);
                    Toggle(box);
                    CheckBackup(progress.Text.Contains($"已看 1/{report.Pending}") && box.IsChecked == true, "progress missing");
                    group.SelectedIndex = 1;
                    CheckBackup(Visible().Count == 3 && Visible()[0] == first, "group filter rebuilt or lost rows");
                    state.SelectedIndex = 5;
                    CheckBackup(Visible().Single() == first, "identical titles share a mark");
                    state.SelectedIndex = 1;
                    CheckBackup(Visible().Count == 2 && !Visible().Contains(first), "viewed item shown as outstanding");
                    for (int i = 2; i <= 4; ++i)
                    {
                        state.SelectedIndex = i;
                        CheckBackup(Visible().Count == 1, "incorrect severity filter " + i);
                    }
                    state.SelectedIndex = 0;
                    search.Text = "  pdf   文档批注 ";
                    CheckBackup(Visible().Count == 1 && QueueMark(Visible()[0]).IsChecked == false, "case or token filtering");
                    search.Text = "PrivateAnchor";
                    CheckBackup(Visible().Count == 0, "a private anchor participated in search");
                    search.Text = "批注";
                    RenderProfilePage(pane, "queue-find", "submissionFind", "submissionState", "btnSubmissionQueue", "btnSubmissionReset");
                    Click("btnSubmissionReset");
                    CheckBackup(group.SelectedIndex == 0 && search.Text.Length == 0 && Visible()[0] == first &&
                        box.IsChecked == true && original == report.ToHtml(), "reset rewrote the report or lost marks");
                    RenderProfilePage(pane, "queue", "submissionFind", "submissionState", "btnSubmissionQueue", "submissionProgress");
                    Click("btnSubmissionQueue");
                    Click("btnSubmissionQueue");
                    CheckBackup(QueueMark(Visible()[0]).IsChecked == true, "mode switch lost progress");
                    var recheck = SubmissionReport.Build(DateTime.Now, files, SubmissionSample, CancellationToken.None);
                    var active = Visible()[0];
                    pane.DisplaySubmission(recheck, "queue");
                    CheckBackup(Visible()[0] == active && QueueMark(active).IsChecked == true, "identical results lost progress");
                    state.SelectedIndex = 5;
                    var edited = SubmissionReport.Build(DateTime.Now, files, SubmissionSample.Replace("thin", "THIN"), CancellationToken.None);
                    pane.DisplaySubmission(edited, "queue");
                    CheckBackup(Visible().Count == report.Pending && state.SelectedIndex == 0 &&
                        progress.Text.Contains("已看 0/"), "same-length edit retained marks or stale filters");
                    Toggle(box);
                    CheckBackup(progress.Text.Contains("已看 0/"), "obsolete control changed current progress");
                    Toggle(QueueMark(Visible()[0]));
                    files[0] = new SubmissionCheck(SubmissionLevel.Review, "文档批注", "批注已更新。");
                    var revised = SubmissionReport.Build(DateTime.Now, files, SubmissionSample.Replace("thin", "THIN"), CancellationToken.None);
                    pane.DisplaySubmission(revised, "queue");
                    CheckBackup(progress.Text.Contains("已看 0/"), "file-only edit retained progress");
                    Click("btnSubmissionChanges");
                    CheckBackup(Find<StackPanel>("submissionTools").Visibility == Visibility.Collapsed &&
                        Visible().Count == 1, "changed outcomes obscured by queue");
                    Click("btnSubmissionQueue");
                    CheckBackup(Visible().Count == revised.Pending && group.SelectedIndex == 0, "queue inherited delta filter");
                    pane.DisplaySubmission(revised, "other");
                    CheckBackup(Find<StackPanel>("submissionTools").Visibility == Visibility.Collapsed, "document change retained queue");
                }
                finally { pane.Shutdown(); }
                return Task.CompletedTask;
            });
            Run("Submission export offers script-free status filters and recovers every item for print", () =>
            {
                var report = SubmissionReport.Build(DateTime.Now, new List<SubmissionCheck>(), SubmissionSample, CancellationToken.None);
                string html = report.ToHtml();
                AssertTrue(html.Contains("type=\"radio\"") && html.Contains("id=\"priority\"") &&
                    html.Contains("id=\"pending\"") && html.Contains("@media screen") &&
                    html.Contains("@media print") && !html.Contains("<script") &&
                    html.Split(new[] { "<article " }, StringSplitOptions.None).Length - 1 == report.Groups.Sum(g => g.Rows.Count),
                    "lost rows or active scripts in filter UI");
            });
        }
    }
}

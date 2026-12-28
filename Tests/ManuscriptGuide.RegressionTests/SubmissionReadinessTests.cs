using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionReadinessTests()
        {
            Run("Submission readiness pinpoints visible field errors, explicit draft marks and unfilled templates", () =>
            {
                string text = "PRIVATE AUTHOR\r\n\r\n错误！未找到引用源。\nError! Bookmark not defined.\r" +
                    "TODO [REF]【待补充】\vClick or tap here to enter text.\r\n";
                var rows = SubmissionReadiness.Inspect(text, CancellationToken.None);
                AssertTrue(rows.Count == 3 && rows[0].Level == SubmissionLevel.Attention &&
                    rows[0].Detail.Contains("第 3、4 段") && rows[0].Target == null &&
                    rows[1].Detail.Contains("共 3 处") && rows[1].Detail.Contains("第 5 段") &&
                    rows[2].Target == "Click or tap here to enter text." && rows[2].Detail.Contains("第 6 段"), "locations or anchors");
                var report = SubmissionReport.Create(DateTime.Now, new List<SubmissionCheck>(), text, CancellationToken.None, null, true);
                var html = report.ToHtml();
                AssertTrue(html.Contains("text.readiness") && html.Contains("readiness.reference") &&
                    !html.Contains("PRIVATE") && !html.Contains("Click or tap") && !html.Contains("TODO") &&
                    !html.Contains("Bookmark not defined") && !html.Contains("未找到引用源"), "marker source in blind HTML");
            });
            Run("Submission readiness keeps ordinary wording, acronyms inside identifiers and numbered citations clear", () =>
            {
                var clear = SubmissionReadiness.Inspect("A_TODO2 TODOx FIXME_X TBD1 [1] [1–4] [Fe] [Ref. 3] " +
                    "Error! Rate undefined. TestError! Reference source not found. 非错误报告。", CancellationToken.None);
                AssertTrue(clear.Count == 3 && clear.All(r => r.Level == SubmissionLevel.Info), "look-alike reported");
                foreach (var marker in new[] { "Error!\u00a0Reference source not found.", "错误! 未定义书签。", "[citation needed]",
                    "【待确认】", "FIXME", "[INSERT AFFILIATION]", "单击或点击此处输入文字。", "[??]" })
                    AssertTrue(SubmissionReadiness.Inspect(marker, CancellationToken.None).Single(r => r.Target != null)
                        .Target == marker, "missed marker " + marker);
            });
            Run("Submission readiness defers incomplete evidence, honors cancellation and invalidates equal edits", () =>
            {
                var token = CancellationToken.None;
                var rows = SubmissionReadiness.Inspect("[REF]\r" + new string('[', 60000), token);
                AssertTrue(rows.Any(r => r.Level == SubmissionLevel.Unknown) && rows.All(r => r.Level != SubmissionLevel.Info),
                    "limit was reported clear");
                try { SubmissionReadiness.Inspect("TODO", new CancellationToken(true)); throw new Exception("not cancelled"); }
                catch (OperationCanceledException) { }
                var now = DateTime.Now;
                var before = SubmissionReport.Build(now, new List<SubmissionCheck>(), "TODO", token);
                var after = SubmissionReport.Refresh(now, new List<SubmissionCheck>(), "done", token, null, false, before);
                AssertTrue(after.Compare(before).Groups.Single(g => g.Provider.Id == "text.readiness").Rows.Single()
                    .RuleId == "readiness.draft", "lost delta for resolved draft");
            });
            RunBackupTest("Package filters local hints without exposing rule text or unresolved source in reports", root =>
            {
                var main = PackageText(root, PackageRole.Main, "SECRET term.\r\nSee Fig. 1.");
                var legend = PackageText(root, PackageRole.Captions, "Figure 1. SECRET target.\n错误!未定义书签。");
                var supplement = PackageText(root, PackageRole.Supplement, "TITLE\n[REF]\n单击或点击此处输入文本。");
                var inputs = new[] { main, legend, supplement };
                var profile = new JournalStandard { Name = "期刊示例", Rules = new List<JournalRule> {
                    new JournalRule { Category = "术语", Source = "SECRET term", Replacement = "SECRET target", AllowFix = true } } };
                var result = PackageAudit.Run(inputs, profile, CancellationToken.None);
                var local = new PackageAuditDialog(profile) { Background = SystemColors.WindowBrush };
                foreach (var item in inputs) CheckBackup(local.Add(item.Role, new[] { item.Path }), "cannot add sample");
                var option = local.Children.OfType<DockPanel>().SelectMany(c => c.Children.OfType<CheckBox>())
                    .Single(c => c.Content.ToString() == "按期刊核对用词");
                CheckBackup(option.IsChecked == false && option.IsEnabled, "journal applied without request");
                option.IsChecked = true;
                option.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                local.ShowResult(result);
                var search = local.Children.OfType<DockPanel>().SelectMany(c => c.Children.OfType<TextBox>()).Single();
                var details = local.Children.OfType<TextBox>().Single();
                CheckBackup(profile.Rules.Single().AllowFix && result.ReviewCount == 4 &&
                    !details.Text.Contains("SECRET target") && System.Net.WebUtility.HtmlDecode(result.ToHtml()).Contains("独立图注 #2 · 交叉引用报错") &&
                    result.ToText().Contains("补充材料 #3 · 草稿标记") && !result.ToHtml().Contains("SECRET") &&
                    !result.ToText().Contains("[REF]") && !result.ToHtml().Contains(root), "lost local hints, unsafe export or wrong scope");
                search.Text = "secret TERM";
                CheckBackup(details.Text.Contains("手工 #1") && !details.Text.Contains("交叉引用报错"), "filter did not match locally");
                search.Text = "unmatched query";
                CheckBackup(details.Text.Contains("没有符合筛选"), "filtered empty treated as pass");
                option.IsChecked = false;
                option.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(search.Text == "" && !details.Text.Contains("SECRET"), "old view survived profile change");
                return Task.CompletedTask;
            });
        }
    }
}

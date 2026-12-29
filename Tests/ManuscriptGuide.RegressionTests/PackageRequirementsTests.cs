using System;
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
        private static void RunPackageRequirementsTests()
        {
            JournalStandard Standard(string source) => new JournalStandard
            {
                Name = "SECRET_journal", RuleScript = source, ScriptEnabled = true
            };
            const string sourceText = "file captions 1 1\nfile supplement 0 2\nfile response 0 0";
            var token = CancellationToken.None;

            Run("Journal file directives recognize required, optional and excluded roles and preserve unrelated lines", () =>
            {
                var source = sourceText + " # keep\nrequire funding";
                var plan = Standard(source).PolicyForSubmission();
                var entry = plan.Entries.Single(row => row.Key == "file-supplement");
                AssertTrue(plan.FileRules.Count == 3 && plan.FileRules[PackageRole.Captions].Min == 1 &&
                    plan.FileRules[PackageRole.Supplement].Max == 2 && plan.FileRules[PackageRole.Response].Max == 0 &&
                    entry.Label == entry.BlindLabel && entry.Line == 2 && entry.Statement == "file supplement 0 2",
                    "file range not represented in the canonical policy");
                var next = Standard(source.Replace("response 0 0", "response 1 1")).PolicyForSubmission();
                AssertTrue(plan.Rewrite(source, next) == source.Replace("response 0 0", "response 1 1"),
                    "editor lost a comment or an unrelated directive");
                var upper = Standard("file captions 1 1\nfile supplement 18 19").PolicyForSubmission();
                AssertTrue(upper.FileRules.Count == 2, "valid 20-file boundary rejected");
                foreach (string invalid in new[] { "file main 1 1", "file response 1", "file response 1 0",
                    "file supplement 0 20", "file response 1 1 extra", "file response -1 0",
                    "file captions 0 1\nfile captions 1 1", "file captions 1 1\nfile supplement 19 19" })
                {
                    try { Standard(invalid).PolicyForSubmission(); throw new Exception("invalid role or range accepted"); }
                    catch (InvalidDataException error)
                    {
                        AssertTrue((int)error.Data["ScriptLine"] == invalid.Split('\n').Length, "wrong error line");
                    }
                }
            });

            RunBackupTest("Missing required captions suppress derivative figure warnings and a corrected package rechecks cleanly", root =>
            {
                var plan = Standard(sourceText);
                var main = PackageText(root, PackageRole.Main, "Introduction\nSee Fig. 1.");
                var caption = PackageText(root, PackageRole.Captions, "Figure 1. Results.");
                var missing = PackageAudit.Run(new[] { main }, plan, token);
                CheckBackup(missing.ReviewCount == 1 && missing.UnknownCount == 0 &&
                    missing.Findings.Any(row => row.Title == "交稿要求 · 独立图注" && row.Detail.Contains("还缺 1 份")) &&
                    !missing.ToText().Contains("引用未找到"), "missing file produced duplicate findings");
                var good = PackageAudit.Run(new[] { main, caption }, plan, token);
                CheckBackup(good.Complete && good.ReviewCount == 0 && !good.ToHtml().Contains("SECRET") &&
                    good.Findings.Count(row => row.Title.StartsWith("交稿要求")) == 3, "file-only journal required a term");
                var submission = PackageAudit.RunSelected(new[] { main, caption }, Standard("require funding"),
                    null, true, true, token, true);
                CheckBackup(submission.ToText().Contains("资助信息") &&
                    !submission.Findings.Any(row => row.Title.StartsWith("期刊用词")),
                    "a declaration-only submission required a word list");
                var extra = PackageText(root, PackageRole.Response, "Response to reviewers\nThank you.");
                var exceeded = PackageAudit.Run(new[] { main, caption, extra }, plan, token);
                CheckBackup(exceeded.Findings.Any(row => row.Title == "交稿要求 · 回复信" &&
                    row.Level == "Review" && row.Detail.Contains("不接收") && row.Detail.Contains("超出 1 份")),
                    "forbidden attachment not flagged");
                return Task.CompletedTask;
            });

            RunBackupTest("Unreadable or partial attachments keep their assigned count without confirming coverage or leaking data", root =>
            {
                var plan = Standard("file supplement 1 1");
                var main = PackageText(root, PackageRole.Main, "See Fig. 1.\nFigure 1. Results.");
                var partial = PackageDoc(root, "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'>" +
                    "<mc:Choice Requires='x'><w:p><w:r><w:t>SECRET</w:t></w:r></w:p></mc:Choice>" +
                    "<mc:Fallback><w:p><w:r><w:t>Fallback</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>");
                foreach (var path in new[] { Path.Combine(root, "SECRET_missing.docx"), partial.Path, main.Path })
                {
                    var selected = new PackageInput(PackageRole.Supplement, path);
                    var result = PackageAudit.Run(new[] { main, selected }, plan, token);
                    var status = result.Findings.Single(row => row.Title == "交稿要求 · 补充材料");
                    CheckBackup(!result.Complete && status.Level == "Unknown" && status.Detail.Contains("已选 1 份") &&
                        !status.Detail.Contains("还缺") && !result.ToText().Contains("SECRET") &&
                        !result.ToHtml().Contains("SECRET"), "partial attachment passed, mislabeled or disclosed");
                }
                return Task.CompletedTask;
            });

            RunBackupTest("File checks detect duplicate visible text and misleading headings without changing roles or old policies", root =>
            {
                var main = PackageText(root, PackageRole.Main, "See Fig. 1.\nFigure 1. Results.");
                var a = PackageText(root, PackageRole.Supplement, "Response to reviewers\nSECRET    sample.");
                var b = PackageText(root, PackageRole.Response, "  Response to reviewers\r\nSECRET sample. ");
                var c = PackageText(root, PackageRole.Supplement, "Different material.\nResponse to reviewers");
                var files = new[] { main, a, b, c };
                var plan = Standard("file supplement 1 1\nfile response 1 1");
                var result = PackageAudit.Run(files, plan, token);
                CheckBackup(result.Findings.Count(row => row.Title.Contains("文件角色待确认")) == 1 &&
                    result.Findings.Any(row => row.Title.Contains("回复信 #3 · 可见文字重复") && row.Detail.Contains("补充材料 #2")) &&
                    result.Findings.Any(row => row.Title.Contains("交稿要求 · 补充材料") && row.Detail.Contains("超出 1 份")) &&
                    !result.ToText().Contains("SECRET") && !result.ToHtml().Contains("SECRET") &&
                    files[1].Role == PackageRole.Supplement, "unsafe overlap, over-count or role inference");
                plan.ScriptEnabled = false;
                foreach (var old in new[] { PackageAudit.Run(files, token), PackageAudit.Run(files, plan, token) })
                    CheckBackup(!old.Findings.Any(row => row.Title.Contains("交稿要求") ||
                        row.Title.Contains("可见文字重复") || row.Title.Contains("文件角色待确认")), "inactive policy changed older checks");
                return Task.CompletedTask;
            });

            RunBackupTest("Study-only plans show the main check opt-in and never promise a word list", root =>
            {
                var dialog = new PackageAuditDialog(Standard("study humans unknown"));
                var preview = dialog.Children.OfType<TextBox>().Single();
                var options = dialog.Children.OfType<DockPanel>().SelectMany(c => c.Children.OfType<CheckBox>()).ToArray();
                var main = options.Single(box => (string)box.Content == "核对主稿");
                var terms = options.Single(box => (string)box.Content == "按期刊核对用词");
                CheckBackup(!terms.IsEnabled && terms.IsChecked == false && preview.Text.Contains("才检查条件声明")
                    && !preview.Text.Contains("已启用的期刊用词"), "misleading study or word list preview");
                main.IsChecked = true;
                main.RaiseEvent(new System.Windows.RoutedEventArgs(Button.ClickEvent));
                CheckBackup(!preview.Text.Contains("才检查条件声明") && preview.Text.Contains("核对主稿"),
                    "scope did not change when main check was enabled");
                return Task.CompletedTask;
            });

            RunBackupTest("Package preview tracks role changes before reading and keeps file and wording opt-ins independent", async root =>
            {
                var plan = Standard(sourceText + "\nrequire funding\nrule \"SECRET_category\" \"afm\" -> upper word nocase");
                var dialog = new PackageAuditDialog(plan);
                var preview = dialog.Children.OfType<TextBox>().Single();
                var choices = dialog.Children.OfType<DockPanel>().SelectMany(panel => panel.Children.OfType<CheckBox>()).ToArray();
                var checkMain = choices.Single(box => (string)box.Content == "核对主稿");
                var files = choices.Single(box => (string)box.Content == "交稿要求");
                var terms = choices.Single(box => (string)box.Content == "按期刊核对用词");
                var main = PackageText(root, PackageRole.Main, "We used afm. See Fig. 1.");
                var caption = Path.Combine(root, "SECRET-not-read-yet.txt");
                CheckBackup(checkMain.IsChecked == false && files.IsChecked == true && terms.IsChecked == false &&
                    dialog.Add(main.Role, new[] { main.Path }) && preview.Text.Contains("还缺 1 份") &&
                    dialog.Add(PackageRole.Captions, new[] { caption }) && !preview.Text.Contains("还缺") &&
                    preview.Text.Contains("尚未读取") && !preview.Text.Contains("SECRET"), "preview read or exposed an input");
                CheckBackup(dialog.ChangeRole(1, PackageRole.Response) && preview.Text.Contains("超出 1 份") &&
                    preview.Text.Contains("还缺 1 份") && dialog.ChangeRole(1, PackageRole.Captions), "stale role counts");
                foreach (var size in new[] { new Size(464, 461), new Size(694, 620) })
                {
                    dialog.Measure(size);
                    dialog.Arrange(new Rect(size));
                    dialog.UpdateLayout();
                    CheckBackup(dialog.DesiredSize.Width <= size.Width && preview.ActualHeight >= 40 &&
                        files.ActualWidth > 0 && terms.ActualWidth > 0 &&
                        terms.TranslatePoint(new Point(terms.ActualWidth, 0), dialog).X < dialog.ActualWidth,
                        "narrow requirement controls are clipped");
                }
                File.WriteAllText(caption, "Figure 1. Results.");
                await dialog.AuditAsync(null);
                CheckBackup(preview.Text.Contains("交稿要求") && !preview.Text.Contains("期刊用词"),
                    "file opt-in ran wording checks");
                CheckBackup(!preview.Text.Contains("投稿核验范围"), "main submission was not opt-in");
                checkMain.IsChecked = true;
                checkMain.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                CheckBackup(preview.Text.Contains("尚未读取"), "main scope change retained stale results");
                await dialog.AuditAsync(null);
                CheckBackup(preview.Text.Contains("主稿 #1 · 投稿核验范围") && preview.Text.Contains("资助信息") &&
                    !preview.Text.Contains("期刊用词") && !preview.Text.Contains("SECRET"), "wrong main snapshot or scope");
                checkMain.IsChecked = false;
                checkMain.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                files.IsChecked = false;
                files.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                terms.IsChecked = true;
                terms.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                CheckBackup(!preview.Text.Contains("交稿要求"), "old requirement results survived an option change");
                await dialog.AuditAsync(null);
                CheckBackup(!preview.Text.Contains("交稿要求") && preview.Text.Contains("期刊用词") &&
                    !preview.Text.Contains("SECRET"), "wording opt-in ran file checks");
            });
        }
    }
}

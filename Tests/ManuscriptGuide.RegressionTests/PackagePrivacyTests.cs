using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunPackagePrivacyTests()
        {
            const string story = "<w:p><w:r><w:t>See Fig. 1.</w:t></w:r></w:p>" +
                "<w:p><w:r><w:t>Figure 1. Synthetic result.</w:t></w:r></w:p>";
            const string core = "<cp:coreProperties xmlns:cp='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' " +
                "xmlns:dc='http://purl.org/dc/elements/1.1/'><dc:creator>SECRET_OWNER</dc:creator></cp:coreProperties>";
            void Attach(PackageInput doc, string path, string xml)
            {
                using (var file = File.Open(doc.Path, FileMode.Open, FileAccess.ReadWrite))
                using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
                using (var output = new StreamWriter(zip.CreateEntry(path).Open(), new UTF8Encoding(false)))
                    output.Write(xml);
            }
            PackageResult Inspect(PackageInput[] inputs, PackagePrivacyScope privacy, bool submit = false) =>
                PackageAudit.RunSelected(inputs, null, null, false, false, CancellationToken.None, submit, privacy: privacy);

            RunBackupTest("Saved privacy is opt-in and checks the actual main role, not the first path", root =>
            {
                var main = PackageDoc(root, story);
                Attach(main, "docProps/core.xml", core);
                var letter = PackageText(root, PackageRole.Response, "Authors: SECRET_TEAM\nteam@example.org");
                var files = new[] { letter, main };
                var original = File.ReadAllBytes(main.Path);
                var prior = PackageAudit.Run(files, CancellationToken.None);
                var one = Inspect(files, PackagePrivacyScope.Main);
                var both = Inspect(files, PackagePrivacyScope.All);
                CheckBackup(prior.PrivacyScope == PackagePrivacyScope.None && prior.ReviewCount == 0 &&
                    one.PrivacyScope == PackagePrivacyScope.Main && one.ReviewCount == 1 &&
                    one.Findings.Any(r => r.Level == "Review" && r.Title.StartsWith("主稿 #2 · 文档作者属性")) &&
                    both.Findings.Any(r => r.Title.StartsWith("回复信 #1") && r.Title.Contains("邮箱")) &&
                    both.ReviewCount > one.ReviewCount && both.UnknownCount == 0, "wrong role or scope");
                foreach (string report in new[] { both.ToHtml(), both.ToText(), both.ToPendingHtml() })
                    CheckBackup(!report.Contains("SECRET") && !report.Contains("example.org") && !report.Contains(root) &&
                        System.Net.WebUtility.HtmlDecode(report).Contains("文件隐私复查 · 全部文件"), "private evidence or missing scope");
                CheckBackup(original.SequenceEqual(File.ReadAllBytes(main.Path)), "source was changed");
                return Task.CompletedTask;
            });

            RunBackupTest("Privacy coverage errors preserve legible body checks and stay in the handoff", root =>
            {
                var input = PackageDoc(root, story + "<w:p><w:r><w:t>错误!未定义书签。</w:t></w:r></w:p>");
                Attach(input, "docProps/core.xml", "<broken>SECRET");
                var result = Inspect(new[] { input }, PackagePrivacyScope.Main);
                CheckBackup(result.ReadCount == 1 && !result.Complete &&
                    result.Findings.Any(r => r.Level == "Unknown" && r.Title.Contains("作者属性")) &&
                    result.Findings.Any(r => r.Level == "Review" && r.Title.Contains("交叉引用报错")) &&
                    result.ToPendingHtml().Contains("作者属性") && !result.ToPendingHtml().Contains("SECRET"),
                    "property corruption suppressed body checks or appeared complete");
                return Task.CompletedTask;
            });

            RunBackupTest("Broken section references remain unverified even with another valid header", root =>
            {
                const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                var input = PackageDoc(root, story + "<w:sectPr><w:headerReference xmlns:r='" + rel +
                    "' r:id='rId2'/></w:sectPr>");
                Attach(input, "word/header1.xml", "<w:hdr xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'/>");
                var files = new[] { input };
                var missing = Inspect(files, PackagePrivacyScope.Main);
                CheckBackup(missing.UnknownCount == 1 && missing.ToText().Contains("页眉页脚引用"), "missing relationships ignored");
                Attach(input, "word/_rels/document.xml.rels",
                    "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" +
                    "<Relationship Id='rId2' Type='" + rel + "/header' Target='header2.xml'/></Relationships>");
                CheckBackup(Inspect(files, PackagePrivacyScope.Main).UnknownCount == 1, "missing target ignored");
                Attach(input, "word/header2.xml", "<w:hdr xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'/>");
                CheckBackup(Inspect(files, PackagePrivacyScope.Main).Complete, "valid section rejected");
                return Task.CompletedTask;
            });

            RunBackupTest("Main submission privacy does not duplicate email checks or infer DOCX data for text", root =>
            {
                var input = PackageText(root, PackageRole.Main, "Contact: team@example.org\nIntroduction\nSee Fig. 1.\nFigure 1. Example.");
                var result = Inspect(new[] { input }, PackagePrivacyScope.Main, true);
                CheckBackup(result.Findings.Count(r => r.Title.Contains("邮箱")) == 1 &&
                    !result.Findings.Any(r => r.Title.Contains("文档作者属性")) && result.EvidenceSummary.Contains("TXT") &&
                    !result.ToHtml().Contains("example.org"), "duplicated or leaked main identity");
                try { Inspect(new[] { input }, (PackagePrivacyScope)12); throw new BackupCheckException("scope accepted"); }
                catch (ArgumentOutOfRangeException) { }
                return Task.CompletedTask;
            });

            RunBackupTest("Changing the privacy selector invalidates exports and stays reachable in narrow Word windows", async root =>
            {
                var dialog = new PackageAuditDialog();
                var main = PackageDoc(root, story);
                Attach(main, "docProps/core.xml", core);
                CheckBackup(dialog.Add(main.Role, new[] { main.Path }), "missing file");
                var footer = dialog.Children.OfType<StackPanel>().Single();
                var select = footer.Children.OfType<ComboBox>().Single();
                var export = footer.Children.OfType<Button>().ElementAt(1);
                var results = dialog.Children.OfType<TextBox>().Single();
                CheckBackup(select.SelectedIndex == 0 && AutomationProperties.GetName(select).Contains("隐私"), "unexpected default");
                await dialog.AuditAsync(null);
                CheckBackup(export.IsEnabled, "initial result missing");
                select.SelectedIndex = 1;
                CheckBackup(!export.IsEnabled && results.Text.Contains("仅复查主稿"), "stale report still available");
                var request = dialog.AuditAsync(null);
                CheckBackup(!select.IsEnabled, "scope changed during check");
                await request;
                CheckBackup(results.Text.Contains("文档作者属性") && select.IsEnabled && export.IsEnabled, "missing property review");
                select.SelectedIndex = 2;
                CheckBackup(!export.IsEnabled, "main-only result reused as all");
                foreach (var size in new[] { new Size(464, 461), new Size(580, 550) })
                {
                    dialog.Measure(size);
                    dialog.Arrange(new Rect(size));
                    dialog.UpdateLayout();
                    CheckBackup(footer.DesiredSize.Width <= size.Width - 36 && results.ActualHeight >= 40 &&
                        select.ActualWidth > 100 && select.TranslatePoint(new Point(0, 0), dialog).X >= 0,
                        "footer clipped");
                }
            });
        }
    }
}

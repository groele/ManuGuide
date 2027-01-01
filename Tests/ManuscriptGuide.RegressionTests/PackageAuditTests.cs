using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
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
        private static void RunPackageAuditTests()
        {
            RunBackupTest("Package selections exclude local hints even while expanded, filtered or refreshed", root =>
            {
                var local = new PackageAuditDialog();
                var report = new PackageResult(2, 2, new System.Collections.Generic.List<PackageFinding>
                {
                    new PackageFinding("Review", "跨文件缩写释义 · #1", "主稿 #1 第 2 段", "PRIVATE-ABC"),
                    new PackageFinding("Unknown", "图注", "请复核编号"),
                    new PackageFinding("Review", "手工 #1", "主稿 #1 第 5 段", "PRIVATE-term → " + new string('x', 256))
                });
                local.ShowResult(report);
                var details = local.Children.OfType<TextBox>().Single();
                var query = local.Children.OfType<DockPanel>().SelectMany(row => row.Children.OfType<TextBox>()).Single();
                var section = local.Children.OfType<Expander>().Single();
                var viewer = (ScrollViewer)section.Content;
                var hints = (TextBlock)viewer.Content;
                string Selected() { details.SelectAll(); return details.SelectedText; }
                CheckBackup(!section.IsExpanded && section.Visibility == Visibility.Visible && viewer.Focusable &&
                    !Selected().Contains("PRIVATE") && hints.Text.Contains("PRIVATE-ABC") &&
                    hints.Text.Contains("PRIVATE-term") && !report.ToHtml().Contains("PRIVATE"),
                    "private terms entered document selection or shared output");
                section.IsExpanded = true;
                local.Measure(new Size(514, 500));
                local.Arrange(new Rect(0, 0, 514, 500));
                local.UpdateLayout();
                CheckBackup(local.DesiredSize.Width <= 514 && details.ActualHeight > 30 &&
                    viewer.ActualHeight > 0 && viewer.ActualHeight <= 83 && !Selected().Contains("PRIVATE"),
                    "expanded hints obscure the narrow report or become selectable");
                query.Text = "private-TERM";
                CheckBackup(Selected().StartsWith("3  ") && Selected().Contains("手工 #1") &&
                    !Selected().Contains("PRIVATE") && !Selected().Contains("缩写释义") &&
                    hints.Text.StartsWith("3  ") && hints.Text.Contains("PRIVATE-term") &&
                    !hints.Text.Contains("PRIVATE-ABC"), "search lost the stable row number or copied a private hint");
                query.Text = "no match";
                CheckBackup(hints.Text.Length == 0 && section.Visibility == Visibility.Collapsed && !section.IsExpanded,
                    "old local labels survived empty results");
                query.Clear();
                section.IsExpanded = true;
                var main = PackageText(root, PackageRole.Main, "New manuscript");
                CheckBackup(local.Add(main.Role, new[] { main.Path }) && hints.Text.Length == 0 &&
                    section.Visibility == Visibility.Collapsed && !section.IsExpanded &&
                    !Selected().Contains("手工 #1"), "new files retained the previous local hints");
                local.ShowResult(report);
                local.ShowResult(new PackageResult(0, 0, new System.Collections.Generic.List<PackageFinding>()));
                CheckBackup(section.Visibility == Visibility.Collapsed && hints.Text.Length == 0,
                    "a fresh report retained stale private output");
                return Task.CompletedTask;
            });

            RunBackupTest("Package matches captions across roles, ranges, panels and separate main and supplementary spaces", root =>
            {
                var main = PackageText(root, PackageRole.Main, "Title: Secret clinical title\n" +
                    "Figure 1 shows the sample. In Figs. 1–2 and 图 3, see Table 1 and 表2. See Fig. 1(a).\n" +
                    "See Supplementary Figures 1 to 2, 图 S1, Supplementary Table 1 and 补表2.\n" +
                    "References\n[1] A publication on Fig. 99, 2020.");
                var legends = PackageText(root, PackageRole.Captions, "Figure 1. Optical profile\nFig. 2 | Measured signal\n" +
                    "图 3：样品\nTable 1 Mean intensity\n表2 变化量");
                var supplement = PackageText(root, PackageRole.Supplement, "图 1：数据\nSupplementary Fig. 2. Another view\n" +
                    "Table S1. Entries\n补表 2：数据");
                var response = PackageText(root, PackageRole.Response, "Manuscript title: SECRET clinical title\nSee Fig. 1.");
                var inputs = new[] { main, legends, supplement, response };
                var before = inputs.Select(i => File.ReadAllBytes(i.Path)).ToArray();
                var audit = PackageAudit.Run(inputs, CancellationToken.None);
                AssertTrue(audit.Complete && audit.ReadCount == 4 && audit.ReviewCount == 0 &&
                    audit.ToText().Contains("9 个不同的标题编号") && audit.ToText().Contains("9 个不同的正文引用编号"),
                    "mixed language or numbering spaces");
                AssertTrue(inputs.Select((item, i) => File.ReadAllBytes(item.Path).SequenceEqual(before[i])).All(s => s),
                    "input changed");
                AssertTrue(PackageAudit.Run(inputs, CancellationToken.None).ToHtml() == audit.ToHtml(), "non-deterministic output");
                return Task.CompletedTask;
            });
            RunBackupTest("Package reports duplicates, unmatched references, gaps and title differences without private text", root =>
            {
                var main = PackageText(root, PackageRole.Main, "Title: SECRET ALPHA\nSee Fig. 1, 图2 and Figure S3.\n" +
                    "Figure 1. SECRET sample\nTable 1: SECRET table");
                var legends = PackageText(root, PackageRole.Captions, "Fig. 1. SECRET sample");
                var supplement = PackageText(root, PackageRole.Supplement, "图S2：对照");
                var response = PackageText(root, PackageRole.Response, "稿件标题：SECRET BETA\nWe discuss 表1 and Fig. 6.");
                var audit = PackageAudit.Run(new[] { main, legends, supplement, response }, CancellationToken.None);
                AssertTrue(audit.Complete && audit.ReviewCount > 4 &&
                    audit.Findings.Count(r => r.Title.Contains("编号重复")) == 2 &&
                    audit.Findings.Any(r => r.Title.Contains("主稿 #1 · 引用未找到") && r.Detail.Contains("图 2") &&
                        r.Detail.Contains("图 S3")) &&
                    audit.Findings.Any(r => r.Title.Contains("断档") && r.Detail.Contains("图 S1")) &&
                    audit.Findings.Any(r => r.Title.Contains("回复信 #4 · 稿件标题")) &&
                    audit.Findings.Any(r => r.Title.Contains("回复信 #4 · 引用未") && r.Detail.Contains("图 6")) &&
                    audit.Findings.Any(r => r.Title.Contains("未见正文引用") && r.Detail.Contains("表 1")),
                    "missing item, numbering gap or response-only citation lost");
                foreach (var output in new[] { audit.ToText(), audit.ToHtml() })
                    AssertTrue(!output.Contains("SECRET") && !output.Contains(root) && !output.Contains(".txt") &&
                        !output.Contains("<script") && !output.Contains("file:"), "sensitive report output");
                return Task.CompletedTask;
            });
            RunBackupTest("Package reads only main DOCX paragraphs and the current field result, across run boundaries", root =>
            {
                var main = PackageDoc(root, "<w:p><w:r><w:t>See Fig</w:t></w:r><w:r><w:t>ure </w:t></w:r>" +
                    "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> SECRET Figure 42 </w:instrText></w:r>" +
                    "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r>" +
                    "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>.</w:t></w:r>" +
                    "<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET Fig. 76</w:t></w:r>" +
                    "<w:drawing><w:txbxContent><w:p><w:r><w:t>Figure 99</w:t></w:r></w:p></w:txbxContent></w:drawing></w:p>" +
                    "<w:p><w:r><w:t>Figure 1. Only visible caption</w:t></w:r></w:p>");
                var bytes = File.ReadAllBytes(main.Path);
                var text = PackageReader.ReadText(main.Path, CancellationToken.None);
                var audit = PackageAudit.Run(new[] { main }, CancellationToken.None);
                AssertTrue(text == "See Figure 1.\rFigure 1. Only visible caption\r" && audit.Complete && audit.ReviewCount == 0 &&
                    bytes.SequenceEqual(File.ReadAllBytes(main.Path)), "field extraction or document mutation");
                return Task.CompletedTask;
            });
            RunBackupTest("Package fails closed for revisions, blocked XML, invalid UTF-8, excessive input and partial sets", root =>
            {
                var main = PackageText(root, PackageRole.Main, "See Fig. 42.");
                var caption = PackageText(root, PackageRole.Captions, "图1：数据");
                File.WriteAllBytes(caption.Path, new byte[] { 255, 254, 76, 0 });
                var audit = PackageAudit.Run(new[] { main, caption }, CancellationToken.None);
                AssertTrue(!audit.Complete && audit.ReadCount == 1 && audit.UnknownCount > 0 && audit.ReviewCount == 0 &&
                    !audit.ToHtml().Contains("SECRET"), "incomplete package produced absence findings");
                foreach (string node in new[] { "<w:ins/>", "<w:del/>", "<w:moveFrom/>", "<w:altChunk/>",
                    "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r></w:p>",
                    "<w:p><w:fldSimple w:instr=\"REF missing\"/></w:p>",
                    "<w:p><w:fldSimple><w:r><w:t> </w:t></w:r></w:fldSimple></w:p>",
                    "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>",
                    "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/><w:fldChar w:fldCharType=\"separate\"/><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>",
                    "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" })
                {
                    var item = PackageDoc(root, "<w:p><w:r><w:t>See Fig. 1</w:t></w:r></w:p>" + node);
                    AssertTrue(!PackageAudit.Run(new[] { item }, CancellationToken.None).Complete, "non-authoritative DOCX accepted");
                }
                var xml = PackageDoc(root, "<w:p/>", "<!DOCTYPE x [<!ENTITY x SYSTEM 'file:///invalid'>]>");
                var huge = PackageText(root, PackageRole.Main, new string('A', 2000001));
                foreach (var item in new[] { xml, huge, PackageText(root, PackageRole.Main, "ADDIN EN.CITE Fig. 567") })
                    AssertTrue(PackageAudit.Run(new[] { item }, CancellationToken.None).ReadCount == 0, "untrusted input accepted");
                File.WriteAllBytes(xml.Path, new byte[] { 0xd0, 0xcf, 0x11, 0xe0 });
                AssertTrue(PackageAudit.Run(new[] { xml }, CancellationToken.None).ToText().Contains("加密"), "protected input status");
                return Task.CompletedTask;
            });
            RunBackupTest("Package rejects ambiguous labels, invalid roles, repeats, remote paths and unselected evidence", root =>
            {
                var main = PackageText(root, PackageRole.Main, "See Fig. 2 and Figs. 4–8000.");
                var other = PackageText(root, PackageRole.Captions, "Fig. 2. Unselected");
                var result = PackageAudit.Run(new[] { main }, CancellationToken.None);
                AssertTrue(!result.Complete && result.ReviewCount == 0, "unbounded range materialized");
                File.WriteAllText(main.Path, "See Fig. 2.");
                AssertTrue(PackageAudit.Run(new[] { main }, CancellationToken.None).ReviewCount == 1, "unselected file was opened");
                foreach (var set in new[] { new[] { main, main }, new[] { other }, new[] { main, new PackageInput(PackageRole.Response, main.Path) },
                    new[] { new PackageInput(PackageRole.Main, @"\\invalid\SECRET\private.docx") },
                    new[] { new PackageInput((PackageRole)999, main.Path) }, new[] { new PackageInput(PackageRole.Main, main.Path + ".docm") },
                    new[] { new PackageInput(PackageRole.Main, Path.Combine(root, "SECRET-nonexistent.docx")) } })
                {
                    var problem = PackageAudit.Run(set, CancellationToken.None);
                    AssertTrue(!problem.Complete && problem.UnknownCount > 0 && !problem.ToText().Contains("SECRET"),
                        "unsafe selection, failed input or path exposed");
                }
                return Task.CompletedTask;
            });
            RunBackupTest("Package separates captions after bibliography, table legends, prose, measurements and caption-only mentions", root =>
            {
                var main = PackageText(root, PackageRole.Main, "Figure 1 shows our result. As shown in Fig. 1, 20 nm is preferred.\n" +
                    "由图1，23%的结果一致。图 1 显示趋势。For reference see 表1.\n" +
                    "References\n[1] A paper discussing Fig. 99.\n图 1 光谱图。另见图 2。\n" +
                    "Figure 2. Another caption.\nTable 1\tSelected results");
                var result = PackageAudit.Run(new[] { main }, CancellationToken.None);
                AssertTrue(result.Complete && result.ReviewCount == 1 &&
                    result.Findings.Any(r => r.Title.Contains("未见正文引用") && r.Detail.Contains("图 2")),
                    "quantity, bibliography or legend misclassified as body callout");
                var unclear = PackageText(root, PackageRole.Captions, "Figures 1–2. Combined captions.");
                var partial = PackageAudit.Run(new[] { main, unclear }, CancellationToken.None);
                AssertTrue(!partial.Complete && partial.ReviewCount == 0, "ambiguous captions generated a verdict");
                return Task.CompletedTask;
            });
            RunBackupTest("Package notices changes and cancellation, and avoids false confidence on empty evidence", root =>
            {
                var main = PackageText(root, PackageRole.Main, "No recognized caption.");
                AssertTrue(!PackageAudit.Run(new[] { main }, CancellationToken.None).Complete, "absent evidence approved");
                var snapshot = PackageReader.Read(main.Path, CancellationToken.None);
                File.AppendAllText(main.Path, " Changed.");
                AssertTrue(!snapshot.StillCurrent(), "stale file accepted");
                try { PackageAudit.Run(new[] { main }, new CancellationToken(true)); throw new Exception("cancellation ignored"); }
                catch (OperationCanceledException) { }
                return Task.CompletedTask;
            });
        }

        private static PackageInput PackageText(string folder, PackageRole role, string text)
        {
            string path = Path.Combine(folder, "SECRET-" + Guid.NewGuid().ToString("N") + ".txt");
            File.WriteAllText(path, text, new UTF8Encoding(true));
            return new PackageInput(role, path);
        }

        private static PackageInput PackageDoc(string folder, string story, string prefix = "")
        {
            string path = Path.Combine(folder, "SECRET-" + Guid.NewGuid().ToString("N") + ".docx");
            using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Create))
            using (var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open(), new UTF8Encoding(false)))
                writer.Write(prefix + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                    "<w:body>" + story + "</w:body></w:document>");
            return new PackageInput(PackageRole.Main, path);
        }
    }
}

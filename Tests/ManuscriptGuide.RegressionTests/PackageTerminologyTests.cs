using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunPackageTerminologyTests()
        {
            RunBackupTest("Package journal terms reconcile files and script entries without exporting words or paths", root =>
            {
                var journal = new JournalStandard
                {
                    Name = "SECRET NAME", ScriptEnabled = true,
                    RuleScript = "# test\nrule \"SECRET CASE\" [\"afm\", \"shg\"] -> upper upright word nocase\n" +
                        "rule \"SECRET STYLE\" \"in situ\" -> keep italic word"
                };
                journal.Rules.Add(new JournalRule { Source = "Figure", Category = "SECRET DISABLED", Enabled = false });
                journal.Rules.Add(new JournalRule { Source = "SECRET variant", Replacement = "SECRET target",
                    Category = "SECRET TYPE", Note = "SECRET NOTE", MatchCase = false, WholeWord = true });
                var main = PackageText(root, PackageRole.Main, "See Fig. 1.\r\n\r\nSECRET variant and SECRET variant.\nSHG in situ.");
                var caption = PackageText(root, PackageRole.Captions, "Figure 1. SECRET target in shg.");
                var supplement = PackageText(root, PackageRole.Supplement, "First line.\rAFM SECRET variant.");
                var response = PackageText(root, PackageRole.Response, "We used SHG.\r\nA second shg measurement.");
                var files = new[] { main, caption, supplement, response };
                var bytes = files.Select(i => File.ReadAllBytes(i.Path)).ToArray();
                var report = PackageAudit.Run(files, journal, CancellationToken.None);
                var manual = report.Findings.Single(r => r.Title == "期刊用词 · 手工 #2");
                var script = report.Findings.Single(r => r.Title == "期刊用词 · 脚本第 2 行 · 第 2 项");
                AssertTrue(report.ReviewCount == 2 && report.Complete &&
                    manual.Detail.Contains("主稿 #1 共 2 处（第 3 段）") &&
                    manual.Detail.Contains("补充材料 #3 共 1 处（第 2 段）") &&
                    manual.Detail.Contains("推荐写法见 独立图注 #2 第 1 段") &&
                    script.Detail.Contains("独立图注 #2 共 1 处") && script.Detail.Contains("回复信 #4 共 1 处") &&
                    script.Detail.Contains("主稿 #1 第 4 段") && !script.Detail.Contains("补充材料") &&
                    manual.LocalHint.Contains("SECRET variant") && manual.LocalHint.Contains("SECRET target") &&
                    report.ToText().Contains("正斜体需在 Word 中复核"), "incomplete evidence or unexpected style check");
                foreach (var output in new[] { report.ToText(), report.ToHtml() })
                    AssertTrue(!output.Contains("SECRET") && !output.Contains("shg") && !output.Contains("SHG") &&
                        !output.Contains(root) && !output.Contains(".txt"), "journal or file content in export");
                AssertTrue(report.ToHtml() == PackageAudit.Run(files, journal, CancellationToken.None).ToHtml() &&
                    files.Select((item, i) => File.ReadAllBytes(item.Path).SequenceEqual(bytes[i])).All(x => x),
                    "input changes or nondeterministic output");
                AssertTrue(!PackageAudit.Run(files, CancellationToken.None).ToText().Contains("期刊用词"),
                    "legacy package checks enabled a journal implicitly");
                return Task.CompletedTask;
            });

            Run("Package term boundaries, case, padded words, expansion and bibliography follow visible text", () =>
            {
                var journal = new JournalStandard
                {
                    ScriptEnabled = true,
                    RuleScript = "rule \"简称\" \"SHG\" -> canonical word\n" +
                        "rule \"扩写\" \"film\" -> \"thin film\" word nocase\n" +
                        "rule \"提示\" \" UV \" -> keep case part\n" +
                        "rule \"缩写\" \"scanning microscopy\" -> \"microscopy\" word"
                };
                var terms = new PackageTerminology(journal, CancellationToken.None);
                terms.Inspect("shg_1 αshg shg\u0301 Xshg SHG和shg的区别\r\nThin film, FILM.\n UV and uv \v" +
                    "scanning microscopy\n6. References\n[1] shg film\nFigure legends\nFigure 1. shg", "主稿 #1", CancellationToken.None);
                var rows = new List<PackageFinding>();
                terms.AppendTo(rows, CancellationToken.None);
                var review = rows.Where(r => r.Level == "Review").ToArray();
                AssertTrue(review.Length == 4 && review[0].Detail.Contains("共 2 处（第 1、8 段）") &&
                    review[1].Detail.Contains("共 1 处（第 2 段）") && review[1].Detail.Contains("推荐写法见") &&
                    review[2].Detail.Contains("共 1 处（第 3 段）") && !review[2].Detail.Contains("推荐写法见") &&
                    review[3].Detail.Contains("共 1 处（第 4 段）") && !review[3].Detail.Contains("推荐写法见"),
                    "word, phrase or reference boundary changed");
                var extra = new PackageTerminology(journal, CancellationToken.None);
                extra.Inspect("引用文献\n[1] shg\n图1：shg\nSupplementary References\n[2] shg", "主稿 #1", CancellationToken.None);
                extra.Inspect("Bibliography\n[1] shg", "补充材料 #2", CancellationToken.None);
                rows.Clear();
                extra.AppendTo(rows, CancellationToken.None);
                AssertTrue(rows.Single(r => r.Level == "Review").Detail == "主稿 #1 共 1 处（第 3 段）。" &&
                    rows.Single(r => r.Level == "Unknown").Detail.Contains("补充材料 #2"),
                    "unheaded appendix caption lost or an all-reference file treated as clean");
            });

            RunBackupTest("Package terminology reads split DOCX runs and keeps uninspected text unknown", root =>
            {
                var rule = new JournalRule { Category = "大小写", Source = "PL", Replacement = "PL", MatchCase = false, WholeWord = true };
                var journal = new JournalStandard { Name = "测试", Rules = new List<JournalRule> { rule } };
                var doc = PackageDoc(root, "<w:p><w:r><w:t>See Fig. 1. PL</w:t></w:r></w:p>" +
                    "<w:p><w:r><w:t>Figure 1. p</w:t></w:r><w:r><w:t>l</w:t></w:r></w:p>");
                var report = PackageAudit.Run(new[] { doc }, journal, CancellationToken.None);
                AssertTrue(report.Complete && report.ReviewCount == 1 &&
                    report.Findings.Single(r => r.Level == "Review").Detail.Contains("第 2 段"), "split run or canonical failure");
                rule.Italic = true;
                rule.Replacement = "";
                var style = PackageAudit.Run(new[] { doc }, journal, CancellationToken.None);
                AssertTrue(!style.Complete && style.ReviewCount == 0 && style.ToText().Contains("字形"), "style-only reported as checked");
                rule.Enabled = false;
                AssertTrue(!PackageAudit.Run(new[] { doc }, journal, CancellationToken.None).Complete,
                    "disabled rules produced an all clear");
                return Task.CompletedTask;
            });

            Run("Package terminology bounds repeated matches, limits example locations and supports cancellation", () =>
            {
                var journal = new JournalStandard { ScriptEnabled = true, RuleScript = "rule \"提示\" \"a\" -> keep part" };
                var token = CancellationToken.None;
                var terms = new PackageTerminology(journal, token);
                terms.Inspect("aa\na\ra\r\na", "主稿 #1", token);
                terms.Inspect(new string('a', 500001), "补充材料 #2", token);
                var rows = new List<PackageFinding>();
                terms.AppendTo(rows, token);
                AssertTrue(rows.Single(r => r.Level == "Review").Detail == "主稿 #1 共 5 处（第 1、2、3 段等）。" &&
                    rows.Single(r => r.Level == "Unknown").Detail.Contains("补充材料 #2"),
                    "partial count reported or missing upper bound");
                var stop = new CancellationToken(true);
                try { new PackageTerminology(journal, stop); throw new Exception("construction ignored cancellation"); }
                catch (OperationCanceledException) { }
                try { terms.Inspect("a", "主稿 #1", stop); throw new Exception("inspection ignored cancellation"); }
                catch (OperationCanceledException) { }
                try { terms.AppendTo(rows, stop); throw new Exception("report ignored cancellation"); }
                catch (OperationCanceledException) { }
            });
        }
    }
}

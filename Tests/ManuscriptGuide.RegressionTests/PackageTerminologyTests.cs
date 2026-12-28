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
            RunBackupTest("Package acronym conflicts survive split DOCX runs, preserve privacy and honor explicit exceptions", root =>
            {
                var main = PackageDoc(root, "<w:p><w:r><w:t>See Fig. 1.</w:t></w:r></w:p>" +
                    "<w:p><w:r><w:t>Scanning electron micro</w:t></w:r><w:r><w:t>scopy (SEM).</w:t></w:r></w:p>");
                var caption = PackageText(root, PackageRole.Captions, "Figure 1. Image\r\n\r\nSurface enhanced microscopy（SEM）.");
                var supplement = PackageText(root, PackageRole.Supplement, "Sensor evaluation method (SEM).");
                var files = new[] { main, caption, supplement };
                var before = files.Select(item => File.ReadAllBytes(item.Path)).ToArray();
                var audit = PackageAudit.Run(files, CancellationToken.None);
                var row = audit.Findings.Single(r => r.Level == "Review");
                AssertTrue(audit.Complete && row.Title == "跨文件缩写释义 · #1" && row.LocalHint.Contains("SEM") &&
                    row.Detail.Contains("主稿 #1 第 2 段") && row.Detail.Contains("独立图注 #2 第 3 段") &&
                    !row.Detail.Contains("补充材料"), "cross-file acronym location, split runs or deduplication");
                foreach (string result in new[] { audit.ToHtml(), audit.ToText() })
                    foreach (string term in new[] { root, "SECRET", "SEM", "Scanning", "microscopy", "Surface", "Sensor" })
                        AssertTrue(!result.Contains(term), "private acronym or definition in shared report");
                var excluded = PackageAudit.Run(files, null, "XRD；aFm，sEm\tTDX", CancellationToken.None);
                AssertTrue(excluded.Complete && excluded.ReviewCount == 0 &&
                    audit.ToHtml() == PackageAudit.Run(files, null, CancellationToken.None).ToHtml() &&
                    files.Select((file, i) => File.ReadAllBytes(file.Path).SequenceEqual(before[i])).All(same => same),
                    "exceptions leaked between checks, modified reports or files");
                return Task.CompletedTask;
            });

            RunBackupTest("Package acronym comparisons skip response letters, citation lists and uncertain matches", root =>
            {
                var main = PackageText(root, PackageRole.Main, "See Fig. 1.\nFigure 1. Result.\n" +
                    "Second-harmonic generation (SHG). Carbon nanotube devices (CND).\n" +
                    "Scanning electron microscopy (SEM). Surface enhanced microscopy (SEM).\n" +
                    "Independent isotope imaging (III).\n6. References\n[1] Stable helium gas (SHG).");
                var supplement = PackageText(root, PackageRole.Supplement,
                    "SECOND\u2011HARMONIC   generation（SHG）. Carbon nanotube device (CND).\n" +
                    "External surface model (SEM). Short harmonic\nsignal (SHG). Some helium gas (ShG).\n" +
                    "In situ microscopy (ISM). Internal ion intensity (III).\nReferences\n[1] Stable helium gas (SHG).");
                var response = PackageText(root, PackageRole.Response, "Super heavy gas (SHG).");
                var result = PackageAudit.Run(new[] { main, supplement, response }, CancellationToken.None);
                AssertTrue(result.Complete && result.ReviewCount == 0 &&
                    result.ToText().Contains("在 2 个可读文件中识别到 3 种符合条件的缩写"),
                    "casing, hyphens, plurals, Roman numerals, non-consecutive words, bibliography or role");
                File.AppendAllText(supplement.Path, "\nFigure legends\nFigure S1. Stable helium gas (SHG).");
                var updated = PackageAudit.Run(new[] { main, supplement, response }, CancellationToken.None);
                AssertTrue(updated.Findings.Any(r => r.LocalHint?.Contains("SHG") == true &&
                    r.Detail.Contains("补充材料 #2 第 8 段")), "caption after references was hidden");
                var missing = new PackageInput(PackageRole.Supplement, Path.Combine(root, "SECRET-missing.txt"));
                var partial = PackageAudit.Run(new[] { main, supplement, missing }, CancellationToken.None);
                AssertTrue(!partial.Complete && partial.Findings.Any(r => r.LocalHint?.Contains("SHG") == true) &&
                    !partial.ToText().Contains("SECRET"), "missing input generated clean verdict or lost confirmed evidence");
                return Task.CompletedTask;
            });

            Run("Package acronyms recognize mixed Chinese boundaries and padded codes without crossing sentence breaks", () =>
            {
                var token = CancellationToken.None;
                var rows = new List<PackageFinding>();
                var audit = new PackageAcronyms(null, token);
                audit.Inspect("用Second\u2013harmonic generation（\u3000SHG\u00a0）检测。\n" +
                    "6. References. \n[1] Stable helium gas (SHG).", "主稿 #1", token);
                audit.Inspect("Second harmonic generation (SHG).\n参考文献。\n[2] Simple harmonic generator (SHG).\n" +
                    "图注。\n图 1：观察Solid helium gas ( \tSHG  )。", "补充材料 #2", token);
                audit.AppendTo(rows, token);
                var row = rows.Single(r => r.Level == "Review");
                AssertTrue(row.Detail.Contains("主稿 #1 第 1 段") && row.Detail.Contains("补充材料 #2 第 5 段"),
                    "punctuated reference headings, mixed text boundary or acronym padding");
                rows.Clear();
                var rejected = new PackageAcronyms(null, token);
                rejected.Inspect("Second harmonic generation (SHG).", "主稿 #1", token);
                rejected.Inspect("Solid helium. Gas (SHG).\nSolid helium，gas (SHG).\nSolid helium\ngas (SHG).\n" +
                    "αSolid helium gas (SHG).\n_Solid helium gas (SHG).\n2Solid helium gas (SHG).\n" +
                    "Solid helium gas (     SHG).\nSolid helium gas （SHG ).\nSolid helium gas (S HG).",
                    "补充材料 #2", token);
                rejected.AppendTo(rows, token);
                AssertTrue(rows.All(r => r.Level == "Info"), "punctuation, identifier or malformed brackets accepted");
            });

            Run("Package acronym evidence distinguishes same-file repeats from conflicts and refuses partial coverage", () =>
            {
                var token = CancellationToken.None;
                var rows = new List<PackageFinding>();
                var audit = new PackageAcronyms(null, token);
                audit.Inspect("Atomic force microscopy (AFM).\r\nAtomic force measurement (AFM).", "主稿 #1", token);
                audit.Inspect("Atomic force microscopy (AFM).", "补充材料 #2", token);
                audit.AppendTo(rows, token);
                AssertTrue(rows.Single(r => r.Level == "Review").Detail.Contains("主稿 #1 第 2 段"),
                    "same-file alternate definition masked cross-file evidence");
                rows.Clear();
                var cap = new PackageAcronyms(null, token);
                cap.Inspect("Atomic force microscopy (AFM).", "主稿 #1", token);
                cap.Inspect("Atomic force measurement (AFM).\n" + string.Concat(Enumerable.Repeat("(AAA)", 50000)),
                    "补充材料 #2", token);
                cap.AppendTo(rows, token);
                AssertTrue(rows.Count == 1 && rows[0].Level == "Unknown" && rows[0].Detail.Contains("5 万"),
                    "candidate limit retained incomplete findings");
                rows.Clear();
                new PackageAcronyms(new string('X', 65537), token).AppendTo(rows, token);
                AssertTrue(rows.Single().Level == "Unknown", "large exclusion list ignored");
                var stop = new CancellationToken(true);
                try { new PackageAcronyms(null, stop); throw new Exception("construction ignored cancellation"); }
                catch (OperationCanceledException) { }
                try { cap.Inspect("abc", "主稿 #1", stop); throw new Exception("inspection ignored cancellation"); }
                catch (OperationCanceledException) { }
                try { cap.AppendTo(rows, stop); throw new Exception("report ignored cancellation"); }
                catch (OperationCanceledException) { }
            });

            Run("Package acronym limits are per submission and never silently truncate results", () =>
            {
                var token = CancellationToken.None;
                var rows = new List<PackageFinding>();
                var codes = Enumerable.Range(0, 4097).Select(i => "Q" + (char)('A' + i / 676) +
                    (char)('A' + (i / 26) % 26) + (char)('A' + i % 26)).ToArray();
                Func<string, string> make = prefix => string.Join("\n", codes.Take(51).Select(code =>
                    prefix + " " + code[1] + "able " + code[2] + "bone " + code[3] + "cell (" + code + ")."));
                var conflicts = new PackageAcronyms(null, token);
                conflicts.Inspect(make("Quiet"), "主稿 #1", token);
                conflicts.Inspect(make("Quality"), "补充材料 #2", token);
                conflicts.AppendTo(rows, token);
                AssertTrue(rows.Count(r => r.Level == "Review") == 50 &&
                    rows.Single(r => r.Level == "Unknown").Detail.Contains("51 种"), "conflict list silently clipped");
                rows.Clear();
                var cap = new PackageAcronyms(null, token);
                cap.Inspect(string.Join("\n", codes.Select(code =>
                    "Quiet " + code[1] + "able " + code[2] + "bone " + code[3] + "cell (" + code + ").")), "主稿 #1", token);
                cap.AppendTo(rows, token);
                AssertTrue(rows.Single().Level == "Unknown" && rows.Single().Detail.Contains("4,096"),
                    "unbounded acronym dictionary");
            });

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

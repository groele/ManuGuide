using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunPackageReferenceCoverageTests()
        {
            Run("Package references retain every parent number across panel groups and mixed punctuation", () =>
            {
                foreach (string text in new[] {
                    "See Figs. 1(a–c), 2(b) and 3d.",
                    "Figs. 1a–1c, 2a,b and 3d show the result.",
                    "See Figs. 1(a)–(d), 2(f), (g) and 3.",
                    "See Figs. 1a, 2d–f and 3b.",
                    "参见图１（Ａ、Ｂ）及２（ｂ～ｄ）和３ｅ。",
                    "如图1a、b及2c与3（d）所示。",
                    "See Fig. 1 (a close-up) and Fig. 2 to Fig. 3.",
                    "Ｆｉｇｓ． １–３ show the results.",
                    "See Fig. 1 (n = 20), Figs. 2–3 (P < 0.05)."
                })
                {
                    var doc = PackageReferences.Parse(text, PackageRole.Main, "main", CancellationToken.None);
                    AssertTrue(!doc.Ambiguous && doc.Captions.Count == 0 && doc.Citations.SetEquals(new[] { 1, 2, 3 }),
                        "panel list stopped early or projected phantom parents for " + text);
                }
            });

            RunBackupTest("Package resolves main and supplement ranges without importing bibliography references", root =>
            {
                var main = PackageText(root, PackageRole.Main,
                    "Figs. 1(a–c), 2(a) and 3b show the waveforms. 见表１。\n" +
                    "See Supporting Information Fig. 1–Supplementary Fig. 3. 见补充材料表１及２。\n" +
                    "6. References.\n[1] PRIVATE-X, calibration of Fig. 88.\n" +
                    "7. Figure legends.\nFigure 1. PRIVATE titles\nFigure 2. Second\nFigure 3. Last\nTable 1. Main");
                var supplement = PackageText(root, PackageRole.Supplement,
                    "图１：曲线\n图２：信号\n附图 3：数据\n表Ｓ１：功率\n表 S2：参数");
                var report = PackageAudit.Run(new[] { main, supplement }, CancellationToken.None);
                AssertTrue(report.Complete && report.ReviewCount == 0 &&
                    report.ToText().Contains("9 个不同的标题编号") &&
                    report.ToText().Contains("9 个不同的正文引用编号") &&
                    !report.ToText().Contains("PRIVATE") && !report.ToHtml().Contains("PRIVATE"),
                    "bibliography, duplicate numbers in distinct spaces or private output");
                return Task.CompletedTask;
            });

            Run("Package reference lists preserve explicit S labels and exclude measured quantities", () =>
            {
                var doc = PackageReferences.Parse("See Figs. 1, S1 and S2, 表1、S1；Supplemental Table 2.\n" +
                    "See Fig. 1, 20–30 nm at each site. 见图１，８０ ± ５ ｍＶ时记录数据。\n" +
                    "See Fig. 1, 15.4 mT and 300 K. 见图1，23％。See Fig. 1, 24 h after treatment.",
                    PackageRole.Main, "main", CancellationToken.None);
                AssertTrue(!doc.Ambiguous && doc.Citations.SetEquals(new[] { 1, 10001, 20001, 20002, 30001, 30002 }),
                    "measurement became a caption key or explicit supplement was dropped");
            });

            Run("Package lists exclude ranges of field, frequency, force, rotation and pixel measurements", () =>
            {
                foreach (string quantity in new[] { "30 mT", "5 to 10 mT", "6–12 T", "80 GHz", "2 THz", "30 dB",
                    "20 ppm", "500 rpm", "11 nN", "5-10 images per specimen", "9 ± 3 pixels", "24 frames per second",
                    "３０　ｍＴ", "100 kHz", "20–30 nm", "15.4 mT", "5 μL", "15.8 mA", "20V was applied", "300K was maintained",
                    "5T was applied", "７Ｗ的功率", "３Ｖ的偏压" })
                {
                    var doc = PackageReferences.Parse("See Fig. 1, " + quantity + ".",
                        PackageRole.Main, "main", CancellationToken.None);
                    AssertTrue(!doc.Ambiguous && doc.Citations.SetEquals(new[] { 1 }),
                        "a measurement became one or more missing figures: " + quantity);
                }

                var actual = PackageReferences.Parse("See Figs. 1, 2a–c, 3(b), and 4 (P < 0.01). " +
                    "See Figures 5, 6V and 7T together with Fig. 8. 见图９至１０。",
                    PackageRole.Main, "main", CancellationToken.None);
                AssertTrue(!actual.Ambiguous && actual.Citations.SetEquals(Enumerable.Range(1, 10)),
                    "a unit prefix in ordinary prose swallowed figure labels");
            });

            Run("Package panel parsing respects list boundaries, large labels and mixed scripts", () =>
            {
                foreach (string list in new[] {
                    "1(a, b, and c), 2(d–f) & 3(A)", "1 (A to C), 2B–D, or 3 (x = 1)",
                    "１（Ａ～Ｃ）、２（ｄ）及３（ｅ）", "1(a)–(c), 2(b), (d) and 3b", "1a–c\u00a0and\u00a02B or 3",
                    "1, 2, AND 3", "1 (A-C), 2(c) & 3d"
                })
                {
                    var doc = PackageReferences.Parse("See Figs. " + list + ".",
                        PackageRole.Main, "main", CancellationToken.None);
                    AssertTrue(!doc.Ambiguous && doc.Citations.SetEquals(new[] { 1, 2, 3 }),
                        "mixed panel syntax changed the parent sequence: " + list);
                }
                var edge = PackageReferences.Parse("See Fig. 9998–9999 and Figs. S 2, S 3. " +
                    "See Table 5, 6 and 7. 见补表１、２及３。", PackageRole.Main, "main", CancellationToken.None);
                AssertTrue(!edge.Ambiguous && edge.Citations.SetEquals(new[] {
                    9998, 9999, 20002, 20003, 10005, 10006, 10007, 30001, 30002, 30003 }),
                    "numeric space changed at a panel or supplement transition");
                foreach (string bad in new[] { "1–0", "1–00001", "1–2foo", "1(a–c", "1, " + new string('9', 8000) })
                    AssertTrue(PackageReferences.Parse("See Figs. " + bad + ".", PackageRole.Main, "main",
                        CancellationToken.None).Ambiguous, "invalid sequence was accepted");
            });

            RunBackupTest("Package treats incomplete, conflicting and unsupported ranges as unverified", root =>
            {
                var captions = PackageText(root, PackageRole.Captions, "Figure 1. One\nFigure 3. Three");
                foreach (string text in new[] {
                    "See Fig. 1–Table 4.", "See Figs. 1–S3.", "See Figs. 1(a–c, 2(d).",
                    "See Fig. 1c–a.", "See Fig. 1a–1a.", "See Figs. 3–1.", "See Fig. 1(a–b–a).",
                    "See Fig. 1(a–b–c).", "See Figs. 1–?.", "See Figs. 1–3–5.", "See Figs. 1–100, 101.", "See Extended Data Fig. 1."
                })
                {
                    var main = PackageText(root, PackageRole.Main, text);
                    var report = PackageAudit.Run(new[] { main, captions }, CancellationToken.None);
                    AssertTrue(!report.Complete && report.UnknownCount > 0 &&
                        report.Findings.Any(row => row.Title.Contains("编号范围")) &&
                        report.Findings.All(row => !row.Title.Contains("未找到") &&
                            !row.Title.Contains("断档") && !row.Title.Contains("未见正文引用")),
                        "uncertain sequence produced a false absence for " + text);
                }
                return Task.CompletedTask;
            });

            Run("Package reference expansion is bounded and observes cancellation even for empty text", () =>
            {
                string range = "See Figs. 1–Fig. 100.\n";
                var exact = PackageReferences.Parse(range, PackageRole.Main, "main", CancellationToken.None);
                AssertTrue(!exact.Ambiguous && exact.Citations.SetEquals(Enumerable.Range(1, 100)),
                    "bounded repeated-label expansion incomplete");
                bool limited = false;
                try { PackageReferences.Parse(string.Concat(Enumerable.Repeat(range, 501)), PackageRole.Main,
                    "main", CancellationToken.None); }
                catch (InvalidDataException) { limited = true; }
                AssertTrue(limited, "reference expansion ignored per-document budget");
                try
                {
                    PackageReferences.Parse("", PackageRole.Main, "main", new CancellationToken(true));
                    throw new Exception("cancellation ignored");
                }
                catch (OperationCanceledException) { }
            });
        }
    }
}

using System;
using System.Linq;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionAuthorYearTests()
        {
            Run("Author-year reconciles narrative, paired, grouped and bilingual names with year suffixes", () =>
            {
                const string text = "Smith (2021) reported this. Jones et al. (2020a) and " +
                    "Smith & Doe (2021) agree (Jones et al., 2020b; Miller and Smith, 2019).\r" +
                    "张三等（2023）提出（李明和王平，2022）。\r6. References:\r" +
                    "Smith, J. (2021). A.\rJones, R. & Doe, J. (2020a). B.\rJones, R. (2020b). C.\r" +
                    "Miller, R., & Smith, A. 2019. D.\r张三，王强，2023. 研究甲。\r李明、王平（2022）研究乙。\r" +
                    "Appendix A\rSmith, J. (2021). Supplemental article.";
                var rows = SubmissionAuthorYear.Inspect(text, CancellationToken.None);
                AssertTrue(rows.All(r => r.Level == SubmissionLevel.Info) &&
                    rows.Any(r => r.Detail.Contains("7 处") && r.Detail.Contains("6 条") && r.Detail.Contains("6 组")),
                    "mixed narrative, year suffixes, Chinese and paired citations");
            });
            Run("Author-year preserves surname particles, apostrophes, grouped dates and repeated titles", () =>
            {
                const string text = "de la Cruz (2019, 2021) found results (O’Neill et al., 2020, p. 3).\r" +
                    "References\rde la Cruz, J. (2019). First.\rde la Cruz, J. (2021). Next.\r" +
                    "O'Neill, R. (2020). Further work.\rSupplementary References\rO'Neill, R. (2020). Extra.";
                var rows = SubmissionAuthorYear.Inspect(text, CancellationToken.None);
                AssertTrue(rows.All(r => r.Level == SubmissionLevel.Info) &&
                    rows.Any(r => r.Detail.Contains("3 处") && r.Detail.Contains("3 条") && r.Detail.Contains("3 组")),
                    "surname particles or grouped narrative dates lost");
            });
            Run("Author-year uses first listed author, grouped suffixes and APA publication dates", () =>
            {
                const string text = "Smith, Jones, and Taylor (2020a, b, 2021) report a finding. " +
                    "(e.g., Singh, Lee, & Davis, 2019a,b, pp. 12–14; see also Brown, 2021).\rReferences\r" +
                    "Smith, J. (2020a). First.\rSmith, J. (2020b). Next.\rSmith, J. (2021). Follow-up.\r" +
                    "Singh, R. (2019a). First.\rSingh, R. (2019b). Next.\rBrown, A. (2021, March 12). Article.";
                var rows = SubmissionAuthorYear.Inspect(text, CancellationToken.None);
                AssertTrue(rows.All(r => r.Level == SubmissionLevel.Info) &&
                    rows.Any(r => r.Detail.Contains("6 处") && r.Detail.Contains("6 条") && r.Detail.Contains("6 组")),
                    "multi-author surname, grouped suffix or month-date entry was not reconciled");
                const string invalid = "(Smith, 2020, b).\rReferences\rSmith, J. (2020b). Example.";
                var unknown = SubmissionAuthorYear.Inspect(invalid, CancellationToken.None);
                AssertTrue(unknown.Any(r => r.Level == SubmissionLevel.Unknown) && unknown.Any(r => r.Detail.Contains("引文 0 处")) &&
                    !unknown.Any(r => r.Title.StartsWith("正文引文") || r.Title.StartsWith("文末条目")),
                    "bare year incorrectly licensed a shorthand suffix");
            });
            Run("Author-year distinguishes bilingual narrative prefixes and physical quantities", () =>
            {
                const string text = "根据张三（2020）及参见Smith等（2021）的数据，材料 (Zn(OH)2) 的峰值（2000 nm）和温度（1850 K）均有变化。" +
                    "（另见李明、王平和赵华，2022）\r参考文献\r张三（2020）中文例子。\rSmith, J. (2021). Title.\r李明（2022）中文例子。";
                var rows = SubmissionAuthorYear.Inspect(text, CancellationToken.None);
                AssertTrue(rows.All(r => r.Level == SubmissionLevel.Info) && rows.Any(r => r.Detail.Contains("3 组")),
                    "prose prefix captured as surname or measurement suppressed citation checks");
            });
            Run("Author-year can compare valid bibliography DOIs despite uncertain body dates", () =>
            {
                const string text = "Smith (2020) and (Jones, n.d.).\rReferences\r" +
                    "Smith, J. (2020). A. doi:10.5555/example\rJones, R. (2021). B. doi:10.5555/example";
                var rows = SubmissionAuthorYear.Inspect(text, CancellationToken.None);
                AssertTrue(rows.Any(r => r.Title == "文末 DOI 重复") && rows.Any(r => r.Level == SubmissionLevel.Unknown) &&
                    !rows.Any(r => r.Title.StartsWith("正文引文") || r.Title.StartsWith("文末条目")),
                    "incomplete body citations suppressed independent DOI checks or triggered a false mismatch");
                var broken = SubmissionAuthorYear.Inspect(text + "\rcontinuation", CancellationToken.None);
                AssertTrue(!broken.Any(r => r.Title == "文末 DOI 重复"), "uncertain reference boundaries were trusted");
            });
            Run("Author-year simple and general paths preserve citation validity and private offsets", () =>
            {
                foreach (string body in new[] { "(Smith, 1800)", "(Smith, 2199)", "(Taylor, 2021)", "(Figure, 2020)" })
                {
                    const string end = "\rReferences\rTaylor, R. (2021). Title.";
                    var plain = SubmissionAuthorYear.Inspect(body + end, CancellationToken.None);
                    var wide = SubmissionAuthorYear.Inspect(body.Replace(", ", "，") + end, CancellationToken.None);
                    AssertTrue(plain.Select(r => r.Title + r.Detail + r.Level).SequenceEqual(
                        wide.Select(r => r.Title + r.Detail + r.Level)) && plain.All(r => r.Target == null || r.Target == body),
                        "ASCII shortcut disagreed with the regular parser");
                }
            });
            Run("Author-year isolates both mismatch directions, duplicate DOI and private anchors", () =>
            {
                const string text = "Study (Brown, 2019; Clark, 2020).\rReferences\r" +
                    "Brown, J. (2019). First doi:10.5555/EXAMPLE\r" +
                    "Taylor, J. (2021). Next https://doi.org/10.5555/example.";
                var rows = SubmissionAuthorYear.Inspect(text, CancellationToken.None);
                AssertTrue(rows.Any(r => r.Title.StartsWith("正文引文") && r.Target == "(Brown, 2019; Clark, 2020)") &&
                    rows.Any(r => r.Title.StartsWith("文末条目") && r.Target?.StartsWith("Taylor") == true) &&
                    rows.Any(r => r.Title == "文末 DOI 重复"), "missing mismatch or DOI");
                foreach (var row in rows)
                {
                    string output = row.Title + row.Detail;
                    AssertTrue(!new[] { "Brown", "Clark", "Taylor", "5555", "2019" }.Any(output.Contains),
                        "identity or identifier reached author-year output");
                    if (row.Target != null)
                        AssertTrue(row.Target.Length <= 100 && text.IndexOf(row.Target, StringComparison.Ordinal) ==
                            text.LastIndexOf(row.Target, StringComparison.Ordinal), "ambiguous author-year anchor");
                }
            });
            Run("Author-year never resolves ambiguous dates or duplicate authors by guessing", () =>
            {
                string[] entries = { "Brown, J. (2021a). A.\rBrown, R. (2021b). B.",
                    "Brown, J. (2021). A.\rBrown, R. (2021). B." };
                foreach (string entry in entries)
                {
                    var rows = SubmissionAuthorYear.Inspect("Brown (2021).\rReferences\r" + entry, CancellationToken.None);
                    AssertTrue(rows.Any(r => r.Title.Contains("同姓同年") && r.Level == SubmissionLevel.Review) &&
                        !rows.Any(r => r.Title.StartsWith("正文引文") || r.Title.StartsWith("文末条目")),
                        "ambiguous citation generated a missing or unused claim");
                }
                const string repeat = "(Brown, 2023) and (Brown, 2023).\rReferences\rSmith, J. (2021). Sample.";
                var result = SubmissionAuthorYear.Inspect(repeat, CancellationToken.None);
                AssertTrue(result.Single(r => r.Title.StartsWith("正文引文")).Target == null, "repeated citation linked");
            });
            Run("Author-year reports unsupported styles, fields, uncertain boundaries and incomplete coverage", () =>
            {
                const string good = "Brown, J. (2021). A.";
                foreach (string text in new[] {
                    null, "", "Brown (2021).", "Brown (2021).\rReferences\rReferences\r" + good,
                    "Brown (2021).\rSupplementary information\rReferences\r" + good,
                    "Brown (2021).\rReferences\r[1] " + good, "Brown (2021).\rReferences\r1. " + good,
                    "\u0013x\u0014Brown (2021)\u0015\rReferences\r" + good,
                    "ADDIN ZOTERO_ITEM CSL_CITATION (Brown, 2023)\rReferences\r" + good,
                    "Brown (2021) and [7]\rReferences\r" + good, "Brown (2022)\rReferences\r" + good + "\rcontinuation",
                    "Brown (2021) and (Jones, n.d.).\rReferences\r" + good,
                    "Brown (2021) and (see Jones (2020)).\rReferences\r" + good,
                    "Brown (2021) and (Data pending, 2022)\rReferences\r" + good, "Figure (2021).\rReferences\r" + good,
                    new string('x', 16385) + "\rReferences\r" + good, new string('x', 2000001) })
                {
                    var rows = SubmissionAuthorYear.Inspect(text, CancellationToken.None);
                    AssertTrue(rows.Any(r => r.Level == SubmissionLevel.Unknown) &&
                        !rows.Any(r => r.Title.StartsWith("文末条目") || r.Title.StartsWith("正文引文")),
                        "uncertain text was accepted or absence inferred");
                }
                bool cancelled = false;
                try { SubmissionAuthorYear.Inspect(good, new CancellationToken(true)); }
                catch (OperationCanceledException) { cancelled = true; }
                AssertTrue(cancelled, "author-year cancellation ignored");
            });
        }
    }
}

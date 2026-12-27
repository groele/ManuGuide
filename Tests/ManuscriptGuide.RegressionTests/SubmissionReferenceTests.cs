using System;
using System.Linq;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RegisterSubmissionReferenceTests()
        {
            Run("Submission references cancel without returning partial matches and keep legacy results", () =>
            {
                const string body = "See [1, 3].\r6. References\r[1] A.\r[2] B.";
                foreach (string input in new[] { null, "", body })
                {
                    var token = new CancellationToken(true);
                    try
                    {
                        SubmissionReferences.InspectCancellable(input, token);
                        throw new Exception("pre-cancelled check returned results");
                    }
                    catch (OperationCanceledException e) { AssertTrue(e.CancellationToken == token, "token changed"); }
                }
                using (var source = new CancellationTokenSource())
                {
                    var candidate = SubmissionReferences.InspectCancellable(body, source.Token);
                    var expected = SubmissionReferences.Inspect(body);
                    AssertTrue(candidate.Count == expected.Count && candidate.Zip(expected, (a, b) =>
                        a.Level == b.Level && a.Title == b.Title && a.Detail == b.Detail && a.Target == b.Target).All(v => v),
                        "cancellable and default results differ");
                }
            });
            Run("Submission reference indexing handles deferred groups, split tokens and field scope", () =>
            {
                string dense = string.Concat(Enumerable.Repeat("See [1].\r", 32768)) +
                    new string('x', 4094) + " [1] " + new string('a', 8192) + "［2］\r" +
                    "See [3] CSL_CITATION\rSee [4] " + new string('x', 4100) + " ADDIN ZOTERO\r" +
                    "References\r[1] First.\r[2] Last.";
                var rows = SubmissionReferences.Inspect(dense);
                AssertTrue(rows.Any(r => r.Detail.Contains("32770 组、2 个不同编号")) &&
                    rows.Any(r => r.Detail.Contains("已跳过含域码")) &&
                    !rows.Any(r => r.Title.Contains("未找到")), "deferred lines lost citations or ignored a trailing field");
                var plain = SubmissionReferences.Inspect("See [2] CSL_CITATION\rReferences\rSmith, J. (2020). Paper.");
                AssertTrue(plain.Single().Detail.Contains("未识别到显式编号"), "body field misreported as bibliography field");
                var raw = SubmissionReferences.Inspect("See [1] \u0013 FIELD \u0014value\u0015\rReferences\r[1] Entry");
                AssertTrue(!raw.Any(r => r.Title == "正文方括号引用") && raw.Any(r => r.Detail.Contains("已跳过含域码")),
                    "raw field after bracket leaked");
            });
            Run("Submission reference DOI probes and unique targets preserve chunk overlaps", () =>
            {
                const string start = "See [1].\rReferences\r";
                string near = "[1] " + new string('a', 16377) + " 10.1234/edge";
                var doi = SubmissionReferences.Inspect(start + near);
                AssertTrue(doi.Any(r => r.Level == SubmissionLevel.Info && r.Title.Contains("DOI") &&
                    r.Detail.Contains("1 个不同 DOI")), "DOI crossing a probe edge lost");
                const string repeat = "[1] Repeated specimen";
                string manuscript = new string('x', 16379) + repeat + "\r" + start + "[1] Original\r" + repeat;
                AssertTrue(SubmissionReferences.Inspect(manuscript).Single(r => r.Title == "文献编号重复").Target == null,
                    "duplicated anchor crossing a chunk edge treated as unique");
            });
            Run("Submission references compare mixed separators, full-width brackets and explicit numbered entries", () =>
            {
                const string text = "研究结果［1， 3–4］，另见【2、4】。\r\n5. 参考文献：\r\n" +
                    "[1] 著者甲\r［2］著者乙\n（3）著者丙\v4. 著者丁\r附录A：补充图\r[1] 附录条目";
                var rows = SubmissionReferences.Inspect(text);
                AssertTrue(rows.Count <= 8 && rows.All(x => x.Level == SubmissionLevel.Info) &&
                    rows.Any(x => x.Detail.Contains("4 条显式编号")) &&
                    rows.Any(x => x.Detail.Contains("2 组、4 个不同编号")), "mixed punctuation or appendix leaked");
                const string western = "Supplementary information is available online. See [1-2; 3].\n" +
                    "WORKS CITED:\n1) Adams\n(2) Brown\n3. Carter\nSupplementary Materials\n[2] Supplement";
                AssertTrue(SubmissionReferences.Inspect(western).All(x => x.Level == SubmissionLevel.Info),
                    "ordinary prose was mistaken for a section or the supplement entered the bibliography");
            });

            Run("Submission references report duplicate numbers, gaps, order and both sides of the citation join", () =>
            {
                const string text = "See [1, 2–3] and [7].\rReferences\r[1] Alpha\r[4] Delta\r" +
                    "[3] Gamma\r[3] Another paper\rAppendix A\r[7] Separate list";
                var rows = SubmissionReferences.Inspect(text);
                AssertTrue(rows.Count <= 8 && rows.Any(x => x.Level == SubmissionLevel.Attention &&
                    x.Detail.Contains("重复编号 3") && x.Target == "[3] Another paper") &&
                    rows.Any(x => x.Detail.Contains("缺号 2") && x.Detail.Contains("倒序") && x.Target == "[4] Delta") &&
                    rows.Any(x => x.Title.Contains("未找到条目") && x.Detail.Contains("2、7") && x.Target == "[1, 2–3]") &&
                    rows.Any(x => x.Title.Contains("未见正文") && x.Detail.Contains("编号 4") && x.Target == "[4] Delta"),
                    "missing audit metrics or unreliable target");
                foreach (var row in rows.Where(x => x.Target != null))
                    AssertTrue(row.Target.Length <= 100 && !row.Target.Any(char.IsControl) &&
                        text.IndexOf(row.Target, StringComparison.Ordinal) == text.LastIndexOf(row.Target, StringComparison.Ordinal),
                        "ambiguous navigation target");
                var same = SubmissionReferences.Inspect("See [1].\nReferences\n[1] Same\n[1] Same");
                AssertTrue(same.Single(x => x.Level == SubmissionLevel.Attention).Target == null, "ambiguous match linked");
                var reverse = SubmissionReferences.Inspect("See [1–3].\nReferences\n1. A\n3. C\n2. B");
                AssertTrue(reverse.Any(x => x.Detail.Contains("倒序")) && !reverse.Any(x => x.Detail.Contains("缺号")),
                    "a reorder was reported as a gap");
            });

            Run("Submission reference targets retain original groups, resolve repeats and skip ambiguous text", () =>
            {
                const string tail = "\rReferences\r[1] First\r[3] Third\r[2] Second\r[5] Fifth";
                var rows = SubmissionReferences.Inspect("See [1, 2]. Eq. [8]. See ［3–5］ and [9]." + tail);
                AssertEqual("［3–5］", rows.Single(x => x.Title.Contains("未找到条目")).Target,
                    "missed the first valid group containing an internal gap");
                AssertEqual("[5] Fifth", rows.Single(x => x.Title.Contains("连续性")).Target,
                    "a temporary jump later filled by another entry was selected");
                var repeated = SubmissionReferences.Inspect("Alpha [6].\rBeta [6]." + tail);
                AssertEqual("Alpha [6].", repeated.Single(x => x.Title.Contains("未找到条目")).Target,
                    "repeated citation must preserve enough original context");
                var same = SubmissionReferences.Inspect("Alpha [6].\rAlpha [6]." + tail);
                AssertTrue(same.Single(x => x.Title.Contains("未找到条目")).Target == null,
                    "ambiguous repeated lines must not navigate to an arbitrary occurrence");
                var shortGroup = SubmissionReferences.Inspect("See [7]." + tail);
                AssertEqual("[7]", shortGroup.Single(x => x.Title.Contains("未找到条目")).Target,
                    "single missing reference past the end of the list");
            });

            Run("Submission references defer unnumbered, mixed, hidden and ambiguous bibliographies", () =>
            {
                foreach (string text in new[]
                {
                    null, "", "Discuss references in the main text [1].\r[1] Alpha",
                    "See [1].\nBibliography\nSmith, J. (2024). Citation.",
                    "See Smith (2024).\nReferences\n(2024) Smith\n2024. Jones",
                    "Author (2020)\nReferences\n1. Alpha\nReferences\n1. Second list",
                    "Supplementary Information\nReferences\n[1] Suppl.",
                    "附录 A\n参考文献\n[1] 附录文献",
                    "附录一　— 数据说明\n参考文献\n[1] 附录文献",
                    "Appendix B – Methods\nReferences\n[1] Appendix only",
                    "Supporting information (SI)\nReferences\n[1] Supplement only",
                    "See [1].\rReferences\r[1] Alpha\rContinuation\r[3] Gamma",
                    "See [1].\rReferences\r[1] Alpha\r[2] Beta\rADDIN ZOTERO_BIBL {}",
                    "See [1].\rReferences\r[1] Alpha\r[3a] Beta",
                    "\u0013 ADDIN ZOTERO_ITEM CSL_CITATION [3] \u0014[2]\u0015\rReferences\r[1] Alpha",
                    "\u0013 ADDIN\r[9] hidden\r\u0015\rReferences\r[1] Alpha",
                    "Smith et al. (2015) and Smith¹.\nLiterature Cited\n1. Alpha\n2. Beta"
                })
                {
                    var rows = SubmissionReferences.Inspect(text);
                    AssertTrue(rows.Any(x => x.Level == SubmissionLevel.Unknown) &&
                        rows.All(x => x.Level != SubmissionLevel.Attention && x.Level != SubmissionLevel.Review),
                        "unsupported bibliography produced a definite mismatch");
                }
            });

            Run("Submission references skip non-citations and reject malformed ranges without a partial match", () =>
            {
                const string tail = "\nReferences\n[1] First\n[2] Second";
                foreach (string example in new[] { "x[3]", "Figure [4]", "Eq. [4]", "区间 [1, 4]", "晶向[100]",
                    "[2018]", "[0,1]", "[3–2]", "[1, 3a]", "[1–9999]", "[2]-[4]", "[9000000000]", "[3, 4", "[[3]]" })
                {
                    var rows = SubmissionReferences.Inspect("See [1]. " + example + tail);
                    AssertTrue(rows.Any(x => x.Level == SubmissionLevel.Unknown) &&
                        rows.Any(x => x.Detail.Contains("1 组、1 个不同编号")) &&
                        rows.All(x => x.Level != SubmissionLevel.Review), "spurious result for " + example);
                }
                var field = SubmissionReferences.Inspect("See [1].\nADDIN EN.CITE [4]" + tail);
                AssertTrue(field.Any(x => x.Detail.Contains("域码")) && !field.Any(x => x.Level == SubmissionLevel.Review),
                    "field code entered the join or caused a false negative inference");
            });

            Run("A joined ADDIN lookalike cannot hide a later field or disqualify valid prose", () =>
            {
                const string tail = "\rReferences\r[1] First";
                var ordinary = SubmissionReferences.Inspect("Reagent YADDIN [1]." + tail);
                AssertTrue(ordinary.All(r => r.Level == SubmissionLevel.Info) &&
                    ordinary.Any(r => r.Detail.Contains("1 组、1 个不同编号")), "part of a word counted as a field");
                foreach (string tag in new[] { "aDdIn ZOTERO_ITEM", "Csl_Citation", "csL_BIBLIOGRAPHY" })
                {
                    var rows = SubmissionReferences.Inspect("Reagent YADDIN and " + tag + " [7]." + tail);
                    AssertTrue(rows.Any(r => r.Level == SubmissionLevel.Unknown && r.Detail.Contains("域码")) &&
                        !rows.Any(r => r.Level == SubmissionLevel.Review || r.Level == SubmissionLevel.Attention),
                        "visible field code became a citation after a lookalike: " + tag);
                    var bibliography = SubmissionReferences.Inspect("See [1].\rReferences\r[1] First 10.1234/test\r" +
                        "[2] Reagent YADDIN and " + tag + " 10.1234/test");
                    AssertTrue(bibliography.Any(r => r.Level == SubmissionLevel.Unknown && r.Detail.Contains("域码")) &&
                        !bibliography.Any(r => r.Title.Contains("DOI 重复")), "field leaked into DOI comparison");
                }
            });

            Run("Section prefilters keep reference headings and stop before later material only", () =>
            {
                foreach (string heading in new[] { "REFERENCES CITED", "bIbliography", "WORKS CITED", "Literature cited",
                    "引用文献", "参考资料" })
                foreach (string stop in new[] { "Tables", "Figure captions", "Notes", "Supplementary figures",
                    "4. Appendix A", "图表说明", "作者贡献", "利益冲突" })
                {
                    var rows = SubmissionReferences.Inspect("Tables\rThe data agree [1].\r" + heading +
                        " ：\r[1] Original\r" + stop + "\r[1] Unrelated");
                    AssertTrue(rows.All(r => r.Level == SubmissionLevel.Info) &&
                        rows.Any(r => r.Detail.Contains("1 条显式编号") && r.Detail.Contains("止于")),
                        "heading, body or ending incorrectly classified: " + heading + " / " + stop);
                }
            });

            Run("Submission DOI checks normalize links and retain balanced suffixes without exporting identifiers", () =>
            {
                const string text = "See [1–3].\rReferences\r[1] Alpha. doi:10.1234/A.B(4).\r" +
                    "[2] Beta. (https://DX.DOI.ORG/10.1234/a.b(4)).\r[3] Gamma. DOI：10.1234/a.b";
                var rows = SubmissionReferences.Inspect(text);
                var doi = rows.Single(r => r.Title.Contains("DOI"));
                AssertTrue(rows.Count <= 8 && doi.Level == SubmissionLevel.Attention &&
                    doi.Title.Contains("重复") && doi.Detail.Contains("1 个 DOI") &&
                    doi.Detail.Contains("编号 1 和 2") && doi.Target != null &&
                    SubmissionReport.UniqueOffset(text, doi.Target) == text.IndexOf("[2] Beta", StringComparison.Ordinal),
                    "case, wrapper, trailing punctuation or DOI target changed");
                var report = SubmissionReport.Build(DateTime.UtcNow, new System.Collections.Generic.List<SubmissionCheck>(),
                    text, System.Threading.CancellationToken.None);
                AssertTrue(report.ToHtml().Contains("文末 DOI 重复") && !report.ToHtml().Contains("10.1234/"),
                    "HTML leaked a raw DOI or lost the duplicate");
            });

            Run("Submission DOI checks separate numbered entries from link continuations and ignore same-entry repeats", () =>
            {
                const string start = "As reported [1–2].\rReferences\r[1] First\rdoi: 10.5555/A-b_C.7\r" +
                    "https://doi.org/10.5555/a-b_c.7?from=abc\r[2] Second\r";
                var once = SubmissionReferences.Inspect(start + "DOI：10.5555/A-b_C.70。");
                AssertTrue(once.All(r => r.Level == SubmissionLevel.Info) &&
                    once.Single(r => r.Title.Contains("DOI")).Detail.Contains("2 个不同 DOI"),
                    "same-entry URL, continuation or suffix prefix counted as another record");
                var dupe = SubmissionReferences.Inspect(start + "https://doi.org/10.5555/a-b_c.7,");
                AssertTrue(dupe.Any(r => r.Level == SubmissionLevel.Attention && r.Title.Contains("DOI") &&
                    r.Target == "[2] Second"), "missing repeated DOI on a continuation");
                var same = SubmissionReferences.Inspect("See [1].\nReferences\n[1] A 10.1111/one. doi:10.1111/ONE.");
                AssertTrue(same.Single(r => r.Title.Contains("DOI")).Level == SubmissionLevel.Info,
                    "identical links on one line were classified as separate entries");
                var tabs = SubmissionReferences.Inspect("See [1,2].\nReferences\n[1]\tAlpha 10.1234/a\n[2]\tBeta 10.1234/a");
                AssertEqual("Beta 10.1234/a", tabs.Single(r => r.Title.Contains("DOI")).Target,
                    "Word tab prevented navigation to the repeated entry");
            });

            Run("Submission DOI checks support author-year paragraphs and report unclear ownership conservatively", () =>
            {
                const string text = "文中见 Smith (2022)。\n参考文献\nSmith, A. (2022). Results.\n" +
                    "https://doi.org/10.1000/xyz.12\n张三，李四（2023）研究进展。 DOI：10.1000/XYZ.12。";
                var rows = SubmissionReferences.Inspect(text);
                AssertTrue(rows.Any(r => r.Level == SubmissionLevel.Unknown && !r.Title.Contains("DOI")) &&
                    rows.Any(r => r.Level == SubmissionLevel.Review && r.Title.Contains("DOI 重复") &&
                    r.Target != null && r.Target.StartsWith("张三", StringComparison.Ordinal)),
                    "author-year audit depended on an explicit list number");
                foreach (string body in new[] { "doi:10.1234/only\rhttps://doi.org/10.1234/only",
                    "[1] A doi:10.1234/abc%2Fmore\r[2] B doi:10.1234/abc",
                    "[1] A doi:10.1234/abc(\r[2] B doi:10.1234/abc",
                    "[1] A doi:10.1234/abc)extra\r[2] B doi:10.1234/abc",
                    "[1] A doi:10.1234/\rabc\r[2] B doi:10.1234/abc",
                    "[1] A doi:10.1234/" + new string('z', 5000) })
                {
                    var dto = SubmissionReferences.Inspect("See [1].\rReferences\r" + body)
                        .Single(r => r.Title.Contains("DOI"));
                    AssertTrue(dto.Level == SubmissionLevel.Unknown && !dto.Title.Contains("重复"),
                        "unsupported suffixes or unclear records produced a false duplicate");
                }
                var several = SubmissionReferences.Inspect("See [1,2].\rBibliography\r1. A 10.1234/main 10.1234/extra\r" +
                    "2. B 10.1234/main").Single(r => r.Title.Contains("DOI"));
                AssertTrue(several.Level == SubmissionLevel.Review, "multi-DOI entries need human review");
            });

            Run("Submission DOI comparison is restricted to the visible bibliography", () =>
            {
                const string text = "See [1]. 10.1234/same\rReferences\r[1] Journal. 10.1234/same\r" +
                    "\u0013 ADDIN ZOTERO_ITEM 10.1234/same\u0014text\u0015\r" +
                    "Appendix A\r[2] Another DOI:10.1234/same";
                AssertTrue(!SubmissionReferences.Inspect(text).Any(x => x.Title.Contains("DOI 重复")),
                    "field code, front matter or appendix entered the bibliography");
                foreach (string s in new[] { "See [1].\rReferences\r[1] A. 10.2 K, 10.123/x 110.1234/y",
                    "See [1].\rReferences\r[1] A. https://example.org/10.1234/x",
                    "See [1].\rReferences\r[1] A. https://example.org/doi.org/10.1234/x",
                    "See [1].\rReferences\r[1] A.\rSupplementary References\r[2] A. 10.1234/x",
                    "See [1].\rReferences\r[1] A.\r6. Appendix B\r[2] A. 10.1234/x",
                    "See [1].\rReferences\r[1] A.\rADDIN EN.REFLIST 10.1234/x",
                    "See [1].\rReferences\r[1] A.\rCSL_BIBLIOGRAPHY 10.1234/x",
                    "See [1].\rReferences\r[1] A.\rADDIN ZOTERO_BIBL 10.1234/x" })
                    AssertTrue(!SubmissionReferences.Inspect(s).Any(x => x.Title.Contains("DOI")),
                        "no DOI in scope should add no check");
            });

            Run("Submission references bound long hostile inputs and summarize repeated intervals", () =>
            {
                var entries = string.Join("\r", Enumerable.Range(1, 500).Select(i => "[" + i + "] Entry"));
                var rows = SubmissionReferences.Inspect(new string('[', 1000000) + "\r" +
                    string.Concat(Enumerable.Repeat("See [1–500]. ", 2500)) + "\rReferences\r" + entries);
                AssertTrue(rows.Count <= 8 && rows.Any(x => x.Detail.Contains("2500 组、500 个不同编号")) &&
                    rows.All(x => x.Level == SubmissionLevel.Info), "range aggregation or output cap");
                var many = SubmissionReferences.Inspect("See [1].\nReferences\n[1] A\n[9999] B");
                AssertTrue(many.All(x => x.Detail.Length < 180) && many.Any(x => x.Detail.Contains("等 9997 个")),
                    "gap enumeration was not summarized");
            });
        }
    }
}

using System;
using System.Linq;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionLengthTests()
        {
            Run("Body length separates English tokens and Han characters, including inner headings and captions", () =>
            {
                var policy = new SubmissionPolicy { BodyWords = 9, BodyHan = 4 };
                const string sample = "Title and names\rAbstract\rExcluded words.\r\nChapter 1: INTRODUCTION\r\n" +
                    "A well-known co‑author’s sample, MoS2 and café. 中文，层𠀀。\r" +
                    "2. Results\rFigure 1. Test.\r6. References\rThese extra words and 字 are excluded.";
                var rows = SubmissionLength.Inspect(sample, policy, CancellationToken.None);
                AssertTrue(rows.Count == 3 && rows[0].Level == SubmissionLevel.Attention &&
                    rows[0].Detail.Contains("10 个英文词") && rows[0].Detail.Contains("超出 1 个") &&
                    rows[1].Level == SubmissionLevel.Info && rows[1].Detail.Contains("4 个汉字") &&
                    rows[2].Detail.Contains("小标题") && rows[2].Detail.Contains("图注") &&
                    rows.All(row => row.Target == null && !row.Detail.Contains("MoS2")), "incorrect mixed counts or leaked evidence");
                policy.BodyWords = 10;
                policy.BodyHan = 3;
                rows = SubmissionLength.Inspect(sample, policy, CancellationToken.None);
                AssertTrue(rows[0].Level == SubmissionLevel.Info && rows[1].Level == SubmissionLevel.Attention &&
                    rows[1].Detail.Contains("超出 1 个"), "independent limits or inclusive maximum");
            });
            Run("Body length shares aliases and numbering and stops at the earliest explicit closing heading", () =>
            {
                var policy = new SubmissionPolicy { BodyWords = 2 };
                policy.AddSection("研究动机", new[] { "Introduction", "Private Motivation" }, 1);
                foreach (var ending in new[] { "致谢", "Acknowledgments", "Declarations", "Author contributions",
                    "Data sharing statement", "Availability of data", "Funding statement", "Sources of funding",
                    "资助信息", "Data availability statement", "Competing interests", "参考文献", "References",
                    "6. Reference list", "Supplementary information", "附录 A", "Appendix B: More" })
                {
                    string sample = "目录\r研究动机……1\rPrivate Motivation\t3\rReferences\t9\r摘要\r不要计数\r" +
                        "II. PRIVATE MOTIVATION\rTwo words.\r" + ending + "\rExclude extra content.\rReferences\rOne entry.";
                    var rows = SubmissionLength.Inspect(sample, policy, CancellationToken.None);
                    AssertTrue(rows.Count == 2 && rows.All(r => r.Level == SubmissionLevel.Info &&
                        !r.Detail.Contains("MOTIVATION") && !r.Title.Contains("研究动机")) &&
                        rows[0].Detail.Contains("2 个英文词"), "incorrect end " + ending);
                }
                var custom = new SubmissionPolicy { BodyWords = 2 };
                custom.AddSection("Introduction", new[] { "overview" }, 1);
                AssertTrue(SubmissionLength.Inspect("overview\rTwo words\rReferences", custom, CancellationToken.None)
                    .First().Detail.Contains("2 个英文词"), "custom initial omitted by heading filter");
                var han = SubmissionLength.Inspect("第 一 章 绪 论\v科 学\r引 言。\r二、声 明\r其他",
                    new SubmissionPolicy { BodyHan = 5 }, CancellationToken.None);
                AssertTrue(han[0].Detail.Contains("4 个汉字"), "prose mistaken for heading");
            });
            Run("Body length rejects ambiguous boundaries, field codes and truncated stories without a passing verdict", () =>
            {
                var policy = new SubmissionPolicy { BodyWords = 20 };
                foreach (string sample in new[] { null, "", "Introduction here.\rBody.\rReferences",
                    "Introduction\rWithout end.", "Introduction\t1\rBody.\rReferences",
                    "Introduction\rThis refers to the References section.", "Introduction\r\rReferences",
                    "引言\rBody\rReferences\rIntroduction\rLater\rReferences", "References\r引言\rBody\r致谢",
                    "Introduction\r\u0013 ADDIN\u0014visible\u0015\rReferences", "Introduction\rCSL_CITATION payload\rReferences",
                    "Introduction\rADDIN EN.CITE payload\rReferences",
                    "Introduction\r" + new string('a', 16385) + "\rReferences", new string('a', 2000001),
                    "Introduction\r" + string.Concat(Enumerable.Repeat("A\r", 50000)) + "References" })
                {
                    var rows = SubmissionLength.Inspect(sample, policy, CancellationToken.None);
                    AssertTrue(rows.Count == 1 && rows[0].Level == SubmissionLevel.Unknown && rows[0].Target == null,
                        "partial body count");
                }
                policy.AddSection("Introduction", new[] { "Funding" }, 1);
                AssertTrue(SubmissionLength.Inspect("Introduction\rBody\rFunding", policy, CancellationToken.None)
                    .Single().Level == SubmissionLevel.Unknown, "closing alias ambiguity");
            });
            Run("Body length identifies separate captions, supplementary sections and bilingual boundaries", () =>
            {
                var policy = new SubmissionPolicy { BodyWords = 3, BodyHan = 2 };
                foreach (string start in new[] { "1. Introduction (引言)", "前 言", "绪论（Introduction）", "第1章 引言 / Introduction" })
                foreach (string end in new[] { "Figure Legends", "Table Captions", "图注（Figure captions）", "表注",
                    "Figure and Table Legends", "Legends to Figures", "Supplementary Data", "Supporting Materials",
                    "Supplementary Materials and Methods", "补充图表", "Code availability", "References（参考文献）" })
                {
                    string sample = "Contents\r\nFigure Legends\t8\r\n" + start + "\r\nA test film. 样品\r\n" +
                        end + "\r\nPrivate data from excluded captions. 文后\r\nReferences";
                    var rows = SubmissionLength.Inspect(sample, policy, CancellationToken.None);
                    AssertTrue(rows.Count == 3 && rows.All(r => r.Level == SubmissionLevel.Info && r.Target == null) &&
                        rows[0].Detail.Contains("3 个英文词") && rows[1].Detail.Contains("2 个汉字") &&
                        rows[2].Detail.Contains("第 3 段") && rows[2].Detail.Contains("第 5 段"),
                        "failed title or boundaries " + start + ", " + end);
                }
            });
            Run("Body length preserves ordinary prose, inline captions and late methods before back matter", () =>
            {
                const string sample = "Introduction\rA test.\rFigure legends describe results.\rFigure 1. Red.\r" +
                    "2. Discussion\r3. Online Methods\rTwo words\rTable Captions\rIgnore this.\rReferences";
                var rows = SubmissionLength.Inspect(sample, new SubmissionPolicy { BodyWords = 13 }, CancellationToken.None);
                AssertTrue(rows.Count == 2 && rows[0].Detail.Contains("13 个英文词") &&
                    rows[1].Detail.Contains("已计入方法") && rows[1].Detail.Contains("独立图注或表注"),
                    "prose, standalone captions or late methods were miscounted");
                foreach (var text in new[] { "A new introduction (引言)", "Introduction (引言) describes the methods",
                    "引言（Results）", "Introduction / Contents", "Introduction （引言)" })
                    AssertTrue(SubmissionLength.Inspect(text + "\rTwo words\rReferences",
                        new SubmissionPolicy { BodyWords = 5 }, CancellationToken.None).Single().Level == SubmissionLevel.Unknown,
                        "partial bilingual phrase became a heading");
            });
            Run("Body length declines early cutoffs and recognizes methods inside a separate supplement", () =>
            {
                var policy = new SubmissionPolicy { BodyWords = 2 };
                policy.AddSection("Methods", new[] { "PRIVATE_EXPERIMENT" }, 1);
                policy.AddSection("Figure captions", new[] { "PRIVATE_CAPTIONS" }, 2);
                foreach (var start in new[] { "References", "Author contributions", "致谢", "PRIVATE_CAPTIONS" })
                foreach (var after in new[] { "Online Methods", "第3章 研究方法", "Results", "PRIVATE_EXPERIMENT" })
                {
                    string text = "Introduction\rTwo words\r" + start + "\rMore text\r" + after + "\rLate text.\rReferences";
                    var row = SubmissionLength.Inspect(text, policy, CancellationToken.None).Single();
                    AssertTrue(row.Level == SubmissionLevel.Unknown && row.RuleId == "length.scope" &&
                        row.Detail.Contains("后置") && !row.Detail.Contains("PRIVATE"), "early cutoff was silently accepted");
                }
                var profile = new JournalStandard { Name = "PRIVATE_JOURNAL", ScriptEnabled = true,
                    RuleScript = "limit body_words 2\nsection \"Introduction\" [\"PRIVATE_INTRO\"]\n" +
                        "section \"Figure captions\" [\"PRIVATE_CAPTIONS\"]" };
                var report = SubmissionReport.Create(DateTime.UtcNow, new System.Collections.Generic.List<SubmissionCheck>(),
                    "PRIVATE_INTRO\rTwo words\rPRIVATE_CAPTIONS\rExtra words.", CancellationToken.None, profile, true);
                var html = report.ToHtml();
                AssertTrue(html.Contains("独立图注或表注") && html.Contains("2 个英文词") &&
                    !html.Contains("PRIVATE") && !html.Contains("Extra words"), "blind output exposed an alias or source text");
                foreach (var supplement in new[] { "Supplementary Information", "Supporting Materials", "Appendix A", "附录一" })
                {
                    var rows = SubmissionLength.Inspect("Introduction\rTwo words\rPRIVATE_CAPTIONS\rFig. 1. Private.\r" +
                        supplement + "\rMethods\rAdditional text.", policy, CancellationToken.None);
                    AssertTrue(rows.Count == 2 && rows.All(x => x.Level == SubmissionLevel.Info && !x.Detail.Contains("PRIVATE")) &&
                        rows[0].Detail.Contains("2 个英文词"), "supplemental methods changed main counts");
                }
            });
            Run("Body scope counts disjoint ranges once, with bilingual headings, CRLF and aliases", () =>
            {
                const string input = "Introduction\r\nA study. 研究\r\n2. PRIVATE_LAB\r\nIgnore this. 方法\r\n" +
                    "3. Results\r\nFilm. 膜\r\nFunding\r\nExcluded\r\nReferences\r\n[1] Citation\r\n" +
                    "Figure legends（图注）\r\nFigure 1. Red. 图\r\nTable Captions\r\nTable 1. Blue. 表\r\n" +
                    "Supplementary Information\r\nFigure legends\r\nNot part of main paper.";
                const string policy = "limit body_words 8\nlimit body_han 4\nsection \"Methods\" [\"PRIVATE_LAB\"]\n";
                const string scopes = "scope exclude_methods\nscope include_captions";
                JournalScriptCompiler.CompilePlan(policy + scopes, false, out var plan);
                var rows = SubmissionLength.Inspect(input, plan, CancellationToken.None);
                AssertTrue(rows.Count == 3 && rows[0].Level == SubmissionLevel.Info && rows[0].Detail.Contains("8 个英文词") &&
                    rows[1].Level == SubmissionLevel.Attention && rows[1].Detail.Contains("5 个汉字") &&
                    rows[2].Detail.Contains("第 3 至 4 段") && rows[2].Detail.Contains("2 组独立图表注") &&
                    rows.All(r => !r.Detail.Contains("PRIVATE") && r.Target == null), "incorrect scope totals or boundaries");
                var report = SubmissionReport.Create(DateTime.UtcNow, new System.Collections.Generic.List<SubmissionCheck>(),
                    input, CancellationToken.None, new JournalStandard { Name = "PRIVATE", ScriptEnabled = true,
                        RuleScript = policy + scopes }, true);
                AssertTrue(!report.ToHtml().Contains("PRIVATE") && !report.ToHtml().Contains("Ignore this") &&
                    report.ToHtml().Contains("2 组独立图表注"), "source text leaked or blind scope suppressed");
            });
            Run("Optional scopes require explicit evidence and never subtract supplementary methods", () =>
            {
                JournalScriptCompiler.CompilePlan("scope exclude_methods", false, out var skip);
                JournalScriptCompiler.CompilePlan("scope include_captions", false, out var add);
                void UnknownScope(string text, SubmissionPolicy policy)
                {
                    var row = SubmissionLength.Inspect(text, policy, CancellationToken.None).Single();
                    AssertTrue(row.Level == SubmissionLevel.Unknown && row.RuleId == "length.scope", "unsafe estimate");
                }
                UnknownScope("Introduction\rTwo words\rReferences\rAppendix A\rMethods\rIgnored.", skip);
                UnknownScope("Introduction\rTwo words\rMethods\rOne\rMethods\rTwo\rReferences", skip);
                UnknownScope("Introduction\rTwo words\rFigure 1. Caption\rReferences", add);
                UnknownScope("Introduction\rTwo words\rReferences\rFigure Legends\r\rTable legends\rTwo words", add);
                UnknownScope("Introduction\rTwo words\rReferences\rAppendix A\rFigure Legends\rExcluded", add);
                skip.AddSection("PrivateTopic", new string[0], 2);
                UnknownScope("Introduction\rTwo words\rMethods\rOne\rPrivateTopic\rTwo\rReferences", skip);
                var only = SubmissionLength.Inspect("Introduction\rTwo words\rMethods\rExcluded\rReferences", skip, CancellationToken.None);
                var last = SubmissionLength.Inspect("Introduction\rTwo words\rFigure legends\rFig. 2. Blue.", add, CancellationToken.None);
                AssertTrue(only[0].RuleId == "length.estimate" && only[0].Detail.Contains("2 个英文词") &&
                    last[0].Detail.Contains("4 个英文词") && last[0].Detail.Contains("未设置上限"), "estimate-only or final captions");
            });
            Run("Body length remains opt-in, language aware and cancellable", () =>
            {
                const string sample = "引言\r汉字\r参考文献";
                AssertTrue(SubmissionLength.Inspect(sample, new SubmissionPolicy(), CancellationToken.None).Count == 0 &&
                    SubmissionLength.Inspect(sample, new SubmissionPolicy { BodyWords = 30 }, CancellationToken.None)
                        .First().Level == SubmissionLevel.Unknown, "missing language approved or implicit requirement");
                AssertTrue(SubmissionLength.Inspect("Introduction\rALADDIN optics\rReferences", new SubmissionPolicy { BodyWords = 2 },
                    CancellationToken.None).First().Detail.Contains("2 个英文词"), "embedded marker mistaken for field");
                bool cancelled = false;
                try { SubmissionLength.Inspect(sample, new SubmissionPolicy { BodyHan = 1 }, new CancellationToken(true)); }
                catch (OperationCanceledException) { cancelled = true; }
                AssertTrue(cancelled, "ignored cancellation");
            });
        }
    }
}

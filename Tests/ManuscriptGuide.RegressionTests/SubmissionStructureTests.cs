using System;
using System.Linq;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionStructureTests()
        {
            Run("Submission structure recognizes bilingual sections and measures only bounded abstracts", () =>
            {
                const string text = "Title, affiliations and correspondence\r\n【摘 要】薄膜稳定。\r\n【关键词】薄膜；光学\r\n" +
                    "ABSTRACT—A well-known sample's optical response.\vThin films.\r1. Introduction\r" +
                    "Words outside the two abstracts must not enter either estimate.\r" +
                    "DATA AVAILABILITY STATEMENT\rNot applicable.\rDeclaration of competing interest: None.\r" +
                    "CRediT authorship contribution statement\rA.B. drafted the paper.\r基金项目：示例项目\r7. References\r" +
                    "Abstract: extra words.\rAuthor contributions: not our own.";
                var rows = SubmissionStructure.Inspect(text);
                AssertTrue(rows.Count == 8 && rows.All(r => r.Level == SubmissionLevel.Info), "bilingual checks");
                AssertTrue(rows.Single(r => r.Title == "中文摘要").Detail.Contains("4 个汉字") &&
                    rows.Single(r => r.Title == "英文摘要").Detail.Contains("7 个英文词"), "incorrect boundaries or tokenization");
                AssertTrue(rows.Where(r => r.Title != "核验范围").All(r => !string.IsNullOrEmpty(r.Target) &&
                    r.Target.Length <= 100 && !r.Target.Any(char.IsControl) && text.Contains(r.Target)), "unsafe locator");
            });
            Run("Submission headings exclude prose, bibliography, contents and ordinary acknowledgments", () =>
            {
                string body = "Abstract........2\rFunding\t4\rReferences\t8\rAbstract algebra as a model\r1. Introduction\r" +
                    "We discuss keywords, funding, conflicts of interest, data availability and author contributions.\r" +
                    "Funding alone cannot explain these observations.\rAcknowledgments\rWe thank our colleagues.\r" +
                    "Data availability in the previous study was a concern.\r" +
                    "The authors declare no conflicting measurements.\r" +
                    "The data supporting the findings of this work were processed with care.\r" +
                    "An unrelated paragraph " + new string('x', 8000) + " Data availability: example.\r";
                foreach (string title in new[] { "References", "7. Bibliography", "Works cited", "参考文献", "参 考 文 献", "参考资料：" })
                {
                    var rows = SubmissionStructure.Inspect(body + title +
                        "\rAbstract: A sample.\rKeywords: x\rFunding: a grant.\rAuthor contributions: X\r" +
                        "Competing interests: None.\rData availability: See our dataset.");
                    AssertTrue(rows.Count == 7 && rows.Skip(1).All(r => r.Level == SubmissionLevel.Review && r.Target == null) &&
                        rows[0].Detail.Contains("参考文献标题"), "body or references counted as declarations " + title);
                }
            });
            Run("Submission evidence flags empty or unfinished templates without claiming a mandatory omission", () =>
            {
                var cases = SubmissionStructure.Inspect("摘要：请填写摘要\r关键词：[TBD]\r引言\r研究\r" +
                    "数据可用性声明\r利益冲突声明：无。\r作者贡献：待补充\r资助信息\r参考文献\r[1] article");
                AssertTrue(cases.Single(r => r.Title == "利益冲突").Level == SubmissionLevel.Info &&
                    cases.Where(r => r.Title != "核验范围" && r.Title != "利益冲突").All(r =>
                        r.Level == SubmissionLevel.Review && r.Target != null), "placeholder or heading-only section misclassified");
                foreach (string text in new[] { null, "", " \r\n\t\a ", "Cover letter\rNo abstract required." })
                    AssertTrue(SubmissionStructure.Inspect(text).All(r => r.Level != SubmissionLevel.Attention),
                        "article type was inferred as a hard requirement");
            });
            Run("Submission abstract estimates require clear boundaries and unambiguous headings", () =>
            {
                foreach (string text in new[]
                {
                    "Abstract\rSome content\rA long body follows\rReferences\r[1] example",
                    "Abstract\rText\rAbstract\rAnother version\rKeywords: test",
                    "Abstract\r" + new string('a', 33000) + "\rIntroduction\rBody"
                })
                {
                    var row = SubmissionStructure.Inspect(text).Single(r => r.Title == "摘要");
                    AssertTrue(row.Level == SubmissionLevel.Unknown && !row.Detail.Contains("英文词") &&
                        row.Target != null, "ambiguous abstract length shown");
                }
                var mixed = SubmissionStructure.Inspect("摘要：薄膜MoS2稳定。\n关键词：半导体\n正文").Single(r => r.Title == "摘要");
                AssertTrue(mixed.Detail.Contains("4 个汉字") && mixed.Detail.Contains("1 个英文词"), "mixed-script metrics");
                var numbered = SubmissionStructure.Inspect("Abstract. Three short words.\rI. INTRODUCTION\rMore words").Single(r => r.Title == "摘要");
                AssertTrue(numbered.Detail.Contains("3 个英文词"), "Roman-numeral heading or inline abstract");
            });
            Run("Common explicit declaration sentences remain hints and one line never satisfies unrelated checks", () =>
            {
                const string text = "Abstract: The best results.\nKey words: sample; response\nIntroduction\n" +
                    "The authors declare no competing financial interests.\n" +
                    "The data that support the findings of this study are available upon reasonable request.\n" +
                    "This work was supported by the Example Foundation.\n";
                var rows = SubmissionStructure.Inspect(text);
                AssertTrue(rows.Count == 7 && rows.Single(r => r.Title == "作者贡献").Level == SubmissionLevel.Review &&
                    rows.Where(r => r.Title != "作者贡献").All(r => r.Level == SubmissionLevel.Info), "anchored statements");
            });
            Run("Heading and statement prefilters preserve case, bracketed labels and varied declaration prefixes", () =>
            {
                const string text = "The reported measurements agree with the literature.\r" +
                    "[ aBsTrAcT ] A short account.\r[ KEY WORDS ] optics; films\rI. INTRODUCTION\r" +
                    "The authors investigated sample stability.\rThe data were analyzed.\rThis is a control.\r" +
                    "THE AUTHORS HAVE NO CONFLICTS OF INTEREST.\r" +
                    "THE DATA SUPPORTING THE FINDINGS OF THIS STUDY were deposited in a repository.\r" +
                    "THIS RESEARCH RECEIVED NO EXTERNAL FUNDING.\r【作者贡献】两位作者共同完成。\r参考文献";
                var rows = SubmissionStructure.Inspect(text, new SubmissionPolicy { AbstractWords = 3, KeywordsMin = 2,
                    RequireData = true, RequireInterests = true, RequireFunding = true, RequireContributions = true });
                AssertTrue(rows.Count == 7 && rows.All(r => r.Level == SubmissionLevel.Info) &&
                    rows.Single(r => r.Title == "摘要").Detail.Contains("3 个英文词") &&
                    rows.Single(r => r.Title == "关键词").Detail.Contains("2 个关键词") &&
                    rows.Single(r => r.Title == "数据可用性").Target.StartsWith("THE DATA", StringComparison.Ordinal) &&
                    rows.Single(r => r.Title == "利益冲突").Target.StartsWith("THE AUTHORS", StringComparison.Ordinal) &&
                    rows.Single(r => r.Title == "资助信息").Target.StartsWith("THIS RESEARCH", StringComparison.Ordinal),
                    "an impossible heading, unrelated prose or folded declaration entered the wrong path");
            });
            Run("Submission structure bounds pathological documents and discloses uninspected text", () =>
            {
                foreach (string text in new[] { new string('x', 4000001) + "\rFunding: hidden",
                    string.Concat(Enumerable.Repeat("a\r", 100001)) + "Data availability: hidden" })
                {
                    var rows = SubmissionStructure.Inspect(text);
                    AssertTrue(rows.Count <= 8 && rows[0].Detail.Contains("未覆盖") &&
                        rows.All(r => r.Level == SubmissionLevel.Unknown && r.Target == null), "partial scan implied absence");
                }
            });
            Run("An empty journal policy preserves all legacy findings and locators", () =>
            {
                const string text = "摘要：稳定薄膜。\r关键词：非线性光学；薄膜\r引言\r作者贡献：待补\r资助信息：无。";
                var expected = SubmissionStructure.Inspect(text);
                foreach (var policy in new[] { null, new SubmissionPolicy() })
                {
                    var actual = SubmissionStructure.Inspect(text, policy);
                    AssertTrue(actual.Count == expected.Count && actual.Zip(expected, (a, b) =>
                        a.Title == b.Title && a.Level == b.Level && a.Target == b.Target && a.Detail == b.Detail).All(x => x),
                        "empty policy changed the default checks");
                }
            });
            Run("Abstract limits apply independently to bounded language-specific estimates", () =>
            {
                const string text = "中文摘要：薄膜MoS2稳定。\rAbstract: A well-known sample's optical response.\r" +
                    "Keywords: optics; spectroscopy\rIntroduction\rOutside the estimates.";
                var policy = new SubmissionPolicy { AbstractHan = 3, AbstractWords = 5 };
                var rows = SubmissionStructure.Inspect(text, policy);
                var zh = rows.Single(r => r.Title == "中文摘要");
                var en = rows.Single(r => r.Title == "英文摘要");
                AssertTrue(zh.Level == SubmissionLevel.Attention && zh.Detail.Contains("4 个汉字") &&
                    zh.Detail.Contains("上限 3") && zh.Detail.Contains("超出 1") && zh.Detail.Contains("人工核对") &&
                    en.Level == SubmissionLevel.Info && en.Detail.Contains("5 个英文词") && en.Detail.Contains("上限 5"),
                    "mixed units, wrong boundaries or equality flagged");
                policy.AbstractHan = 4;
                policy.AbstractWords = 3;
                rows = SubmissionStructure.Inspect(text, policy);
                AssertTrue(rows.Count == 8 && rows.Single(r => r.Title == "中文摘要").Level == SubmissionLevel.Info &&
                    rows.Single(r => r.Title == "英文摘要").Detail.Contains("超出 2") &&
                    rows.Single(r => r.Level == SubmissionLevel.Attention).Target == "Abstract: A well-known sample's optical response.",
                    "English excess or locator inaccurate");
                AssertTrue(!SubmissionStructure.Inspect("摘要：MoS2 与 WSe2。\r引言",
                    new SubmissionPolicy { AbstractWords = 1 }).Any(r => r.Level == SubmissionLevel.Attention),
                    "a word limit was applied to a Chinese abstract");
            });
            Run("No definite length violations for reversed, unmatched, duplicate or placeholder abstracts", () =>
            {
                var policy = new SubmissionPolicy { AbstractHan = 1, AbstractWords = 1 };
                foreach (string text in new[]
                {
                    "Abstract: 光学薄膜。\rKeywords: thin films", "摘要：Words in English.\r引言",
                    "Abstract: [Insert your summary here]\rIntroduction", "Abstract: Several words.\rReferences",
                    "Abstract: [Click or tap here to enter text.]\rIntroduction", "摘要：请在此填写摘要\r引言",
                    "Abstract: Insert your text here " + new string('a', 320) + "\rIntroduction",
                    "Keywords: sample\rAbstract: Several words.\rIntroduction", "Introduction\rAbstract: Several words.\rKeywords: a",
                    "Abstract: First version.\rAbstract: Second version.\rIntroduction"
                })
                {
                    var row = SubmissionStructure.Inspect(text, policy).Single(r => r.Title == "摘要");
                    AssertTrue((row.Level == SubmissionLevel.Unknown || row.Level == SubmissionLevel.Review) &&
                        !row.Detail.Contains("超出"), "unsafe abstract comparison: " + text);
                }
            });
            Run("Keyword ranges count phrases, not words, nested commas or quotation marks", () =>
            {
                var policy = new SubmissionPolicy { KeywordsMin = 3, KeywordsMax = 3 };
                foreach (string text in new[]
                {
                    "Key words - thin films; Raman (A, B); 2D materials", "【关键词】：光学、薄膜、层状材料。",
                    "Index terms—“one, two”, alpha-beta, thin film", "KEY-WORDS\rthin film | A[B,C] | optics",
                    "Keywords\t2D materials；structural analysis；optics", "关键词：光学（薄膜，块体），界面，晶体",
                    "Key words. thin films • elastic limit • light scattering"
                })
                {
                    var row = SubmissionStructure.Inspect(text + "\rIntroduction", policy).Single(r => r.Title == "关键词");
                    AssertTrue(row.Level == SubmissionLevel.Info && row.Detail.Contains("3 个关键词") && row.Target != null &&
                        text.Contains(row.Target) && row.Target.Length <= 100 && !row.Target.Any(char.IsControl),
                        "incorrect keyword handling: " + text + " " + row.Detail);
                }
                var few = SubmissionStructure.Inspect("Keywords: thin film; optical response\rIntroduction", policy)
                    .Single(r => r.Title == "关键词");
                var many = SubmissionStructure.Inspect("关键词：薄膜；块体；光谱；界面；晶体\r引言", policy)
                    .Single(r => r.Title == "关键词");
                AssertTrue(few.Level == SubmissionLevel.Attention && few.Detail.Contains("2 个关键词") &&
                    few.Detail.Contains("还差 1") && many.Level == SubmissionLevel.Attention &&
                    many.Detail.Contains("5 个关键词") && many.Detail.Contains("超出 2"), "keyword range arithmetic");
            });
            Run("Keyword list ambiguity never generates a false count or combines languages", () =>
            {
                var policy = new SubmissionPolicy { KeywordsMin = 4, KeywordsMax = 6 };
                foreach (string text in new[]
                {
                    "关键词：光学，材料\rKeywords: optics, materials", "Keywords: films;; interfaces",
                    "Keywords: (thin, film; optics", "Keywords: alpha, beta; gamma", "Keywords: alpha; beta\rmore; terms",
                    "Keywords: alpha; beta;", "Introduction\rKeywords: alpha; beta", "Keywords: " + new string('a', 4200)
                })
                {
                    var row = SubmissionStructure.Inspect(text + "\rIntroduction", policy).Single(r => r.Title == "关键词");
                    AssertTrue(row.Level == SubmissionLevel.Unknown && !row.Detail.Contains("还差") &&
                        !row.Detail.Contains("超出"), "ambiguous keywords given a definitive count");
                }
                foreach (string text in new[] { "Title", "Keywords", "Keywords: [TBD]", "Keywords: keyword 1; keyword 2",
                    "关键词：关键词1；关键词2", "Keywords: N/A", "关键词：无" })
                {
                    var row = SubmissionStructure.Inspect(text + "\rIntroduction", policy).Single(r => r.Title == "关键词");
                    AssertTrue(row.Level == SubmissionLevel.Attention && row.Detail.Contains("4 至 6") &&
                        !row.Detail.Contains("还差"), "required keyword evidence absent or templated");
                }
                AssertTrue(!SubmissionStructure.Inspect("Title\rIntroduction", new SubmissionPolicy { KeywordsMax = 4 })
                    .Any(r => r.Level == SubmissionLevel.Attention), "maximum alone made keywords mandatory");
                AssertTrue(SubmissionStructure.Inspect("Keywords: sample; another\rIntroduction",
                    new SubmissionPolicy { KeywordsMin = 5, KeywordsMax = 2 }).Single(r => r.Title == "关键词").Level ==
                    SubmissionLevel.Unknown, "inconsistent limits produced a spurious violation");
            });
            Run("Required declarations distinguish missing, template, optional and explicit none statements", () =>
            {
                var policy = new SubmissionPolicy { RequireData = true, RequireInterests = true,
                    RequireContributions = true, RequireFunding = true };
                const string text = "Introduction\rData availability: Not applicable.\rCompeting interests: None.\r" +
                    "Author contributions: [TBD]\rFunding\rReferences\rFunding: ignored.";
                var rows = SubmissionStructure.Inspect(text, policy);
                AssertTrue(rows.Count(r => r.Level == SubmissionLevel.Attention) == 2 &&
                    rows.Single(r => r.Title == "数据可用性").Level == SubmissionLevel.Info &&
                    rows.Single(r => r.Title == "利益冲突").Level == SubmissionLevel.Info &&
                    rows.Single(r => r.Title == "作者贡献").Detail.Contains("模板") &&
                    rows.Single(r => r.Title == "资助信息").Detail.Contains("仅见标题"), "required declarations");
                policy.RequireFunding = false;
                rows = SubmissionStructure.Inspect("正文\r参考文献\rData availability: repository", policy);
                AssertTrue(rows.Count(r => r.Level == SubmissionLevel.Attention) == 3 &&
                    rows.Where(r => r.Level == SubmissionLevel.Attention).All(r => r.Target == null && r.Detail.Contains("人工核对")) &&
                    rows.Single(r => r.Title == "资助信息").Level == SubmissionLevel.Info &&
                    rows.Single(r => r.Title == "资助信息").Detail.Contains("未列为必选"), "optional or absent declaration");
                policy.KeywordsMin = 3;
                var partial = SubmissionStructure.Inspect("Funding\r" + new string('x', 4000000) + "\rKeywords: ignored", policy);
                AssertTrue(partial.All(r => r.Level == SubmissionLevel.Unknown), "incomplete search claimed missing evidence");
            });
        }
    }
}

using System;
using System.Linq;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionSectionsTests()
        {
            SubmissionPolicy Policy(bool ordered = true)
            {
                var policy = new SubmissionPolicy();
                policy.AddSection("引言", new[] { "Introduction" }, 1);
                policy.AddSection("方法", new[] { "Methods", "Materials and Methods", "研究方法" }, 2);
                policy.AddSection("结果", new[] { "Results" }, 3);
                if (ordered) policy.AddOrder(4);
                return policy;
            }

            Run("Required section aliases accept standalone bilingual headings and bounded numbering", () =>
            {
                var policy = Policy();
                AssertTrue(SubmissionSections.Normalize(" 【引　言】 ：") == SubmissionSections.Normalize("引言") &&
                    SubmissionSections.Normalize("  maTERials\u00a0  and   methods:") ==
                    SubmissionSections.Normalize("Materials and Methods"), "different policy and manuscript keys");
                foreach (var text in new[]
                {
                    "Title\r\nI. INTRODUCTION\r\nOpen.\r\n2.1 Materials\u00a0 and Methods:\r\nDetails.\r\nIII. Results\r\nResults text.",
                    "Chapter 1 Introduction\rOpen.\rSection II: Methods\rDetails.\rPart 3 Results\rContent.",
                    "第 一 章 引 言\r正文\r（二）研 究 方 法：\r过程\r三、【结果】\r数据\r参 考 文 献\r[1] text",
                    "1 Introduction\vOpen.\v２．１　Methods\vExperiment.\v3. Results\vResults text.\vAppendix A: Details\vMethods"
                })
                {
                    var rows = SubmissionSections.Inspect(text, policy, CancellationToken.None);
                    AssertTrue(rows.Count == 4 && rows.All(r => r.Level == SubmissionLevel.Info) &&
                        rows[0].Title == "第 1 项 · 引言" && rows[3].Title == "章节顺序", "valid numbered structure");
                    AssertTrue(rows.Take(3).All(r => r.Target != null && SubmissionReport.UniqueOffset(text, r.Target) >= 0) &&
                        rows.All(r => !r.Detail.Contains("INTRODUCTION") && !r.Detail.Contains("Experiment.")), "unsafe locator or text disclosure");
                }
            });
            Run("Section checks reject contents, sentence fragments, reference titles and appendix-only evidence", () =>
            {
                string intro = "Title\rContents\rIntroduction........1\rMethods\t2\rResults……3\rReferences\t9\r" +
                    "The Introduction and Methods are discussed here.\rMethods: an overview.\rIn the Results section we show data.\r";
                foreach (var stop in new[] { "References", "6. Bibliography", "参 考 文 献", "Appendix", "附录 A", "Supplementary Information" })
                {
                    var rows = SubmissionSections.Inspect(intro + stop + "\rIntroduction\rbody\rMethods\rbody\rResults\rbody",
                        Policy(false), CancellationToken.None);
                    AssertTrue(rows.Count == 3 && rows.All(r => r.Level == SubmissionLevel.Attention && r.Target == null),
                        "false heading evidence after " + stop);
                }
            });
            Run("Repeated, empty, reversed or unlocatable sections never imply a verified order", () =>
            {
                var repeated = SubmissionSections.Inspect("Introduction\r\rMethods\rBody\r研究方法\rOther\rResults\rReferences\r[1] Work",
                    Policy(), CancellationToken.None);
                AssertTrue(repeated[0].Level == SubmissionLevel.Review && repeated[1].Level == SubmissionLevel.Review &&
                    repeated[1].Target == null && repeated[1].Detail.Contains("2") && repeated[2].Level == SubmissionLevel.Review &&
                    repeated[3].Level == SubmissionLevel.Unknown, "duplicate or empty sections");
                const string reversed = "Results\rData\rIntroduction\rMethods are detailed below.\rMethods\rText\r";
                var rows = SubmissionSections.Inspect(reversed, Policy(), CancellationToken.None);
                AssertTrue(rows[1].Target == null && rows.Take(3).All(r => r.Level == SubmissionLevel.Info) &&
                    rows.Last().Level == SubmissionLevel.Attention &&
                    SubmissionSections.Inspect(reversed, Policy(false), CancellationToken.None).Count == 3,
                    "ambiguous target, wrong order or unrequested ordering");
            });
            Run("Partial section coverage stays unknown and cancellation interrupts even an empty result", () =>
            {
                var policy = Policy();
                foreach (var sample in new[]
                {
                    null, "", " \r\n\t", new string('X', 16385) + "\rMethods\rBody",
                    string.Concat(Enumerable.Repeat("Line\r", 50000)) + "Methods\rbody\r",
                    new string('X', 1999992) + "\rMethods with data"
                })
                {
                    var rows = SubmissionSections.Inspect(sample, policy, CancellationToken.None);
                    AssertTrue(rows[0].Title == "章节核验范围" && rows[0].Level == SubmissionLevel.Unknown &&
                        rows.All(r => r.Level != SubmissionLevel.Attention) && rows.Last().Level == SubmissionLevel.Unknown,
                        "unsupported negative verdict");
                }
                AssertTrue(SubmissionSections.Inspect("Methods", new SubmissionPolicy(), CancellationToken.None).Count == 0,
                    "empty profile created a requirement");
                bool cancelled = false;
                try { SubmissionSections.Inspect("", policy, new CancellationToken(true)); }
                catch (OperationCanceledException) { cancelled = true; }
                AssertTrue(cancelled, "section scan ignored cancellation");
            });
        }
    }
}

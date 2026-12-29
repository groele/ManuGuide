using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunJournalTrialTests()
        {
            var token = CancellationToken.None;
            JournalStandard Script(string source) => new JournalStandard
            {
                Name = "SECRET JOURNAL", ScriptEnabled = true, RuleScript = source, GuidelineSource = "SECRET URL"
            };

            Run("Journal trial compares activated rules only and never discloses the source or mutates repair grants", () =>
            {
                var current = new JournalStandard { Name = "SECRET baseline" };
                var rule = new JournalRule { Category = "SECRET", Source = "SECRETQUANT", Replacement = "SECRETWORD",
                    Note = "SECRET annotation", AllowFix = true, WholeWord = true };
                current.Rules.Add(rule);
                var trial = Script("rule \"SECRET script\" \"afm\" -> upper word nocase fix\nrequire funding");
                trial.ScriptAllowFix = true;
                trial.Rules.Add(rule.Copy());
                string sample = "SECRETQUANT\r\n\r\nafm AFM afm\r\nReferences\r\nafm SECRETQUANT";
                var res = JournalTrial.Run(current, trial, sample, token);
                AssertTrue(res.ReviewCount == 3 && res.UnknownCount == 0 &&
                    res.Details.Contains("当前") && res.Details.Contains("待确认 1 项") &&
                    res.Details.Contains("手工 #1") && res.Details.Contains("脚本第 1 行") &&
                    res.Details.Contains("共 2 处（第 3 段") && !res.Details.Contains("第 5 段") &&
                    res.Details.Contains("资助信息") && !res.Details.Contains("摘要") &&
                    !res.Details.Contains("SECRET") && !res.Details.Contains("afm") && !res.Details.Contains("AFM") &&
                    !res.Summary.Contains("SECRET") && current.Rules[0] == rule && rule.AllowFix &&
                    trial.Rules[0].AllowFix && trial.ScriptAllowFix && trial.ForScan().Rules.Last().AllowFix &&
                    JournalTrial.Run(current, trial, sample, token).Details == res.Details,
                    "unexpected term, declaration, permission or comparison state");
            });

            Run("Journal trial refuses to treat absent rules, disabled scripts or formatting alone as a passing sample", () =>
            {
                var blank = new JournalStandard { Name = "Legacy", RuleScript = "require funding" };
                blank.Rules.Add(new JournalRule { Category = "Type", Source = "EXAMPLE", Enabled = false });
                var report = JournalTrial.Run(null, blank, "EXAMPLE", token);
                AssertTrue(report.UnknownCount == 1 && report.ReviewCount == 0 &&
                    !report.Details.Contains("资助信息") && !report.Details.Contains("当前"), "disabled rule evaluated");
                blank.Rules[0].Enabled = true;
                blank.Rules[0].Italic = false;
                report = JournalTrial.Run(null, blank, "EXAMPLE", token);
                AssertTrue(report.UnknownCount == 1 && report.ReviewCount == 0 &&
                    report.Details.Contains("正斜体") && !report.Details.Contains("EXAMPLE"), "style-only false pass");
                blank.Rules[0].Replacement = "Example";
                report = JournalTrial.Run(null, blank, "EXAMPLE", token);
                AssertTrue(report.UnknownCount == 1 && report.ReviewCount == 1, "mixed formatting lost text rule");
                blank.Rules[0].Italic = null;
                report = JournalTrial.Run(null, blank, "References\nEXAMPLE", token);
                AssertTrue(report.UnknownCount == 1 && report.ReviewCount == 0, "bibliography-only sample passed");
                blank.Rules.Clear();
                blank.Formats["SECRET layout"] = new Dictionary<string, object> { ["FontSize"] = 10.5f };
                report = JournalTrial.Run(null, blank, "EXAMPLE", token);
                AssertTrue(report.UnknownCount == 1 && report.ReviewCount == 0 &&
                    report.Details.Contains("版式") && !report.Details.Contains("SECRET"), "layout evaluated or disclosed");
            });

            Run("Journal trial covers configured sections, body limits and explicit manual citations, with private titles", () =>
            {
                var profile = Script("section \"SECRET lab\"\nlimit body_words 2\ncitations manual");
                var res = JournalTrial.Run(null, profile, "Introduction\nOne two three.\nReferences\n[1] SECRET.", token);
                AssertTrue(res.ReviewCount == 2 && res.UnknownCount == 1 && res.Details.Contains("必需章节 1") &&
                    res.Details.Contains("超出 1 个") && !res.Details.Contains("SECRET"), "wrong policy scope");
                var partial = JournalTrial.Run(null, Script("limit body_words 20"), "Only an excerpt", token);
                AssertTrue(partial.UnknownCount > 0 && partial.ReviewCount == 0, "uncertain word scope passed");
                var authors = JournalTrial.Run(null, Script("citations author_year"),
                    "See (Privateauthor, 2024).\nReferences\nConfidential, A. (2023). SECRET research.", token);
                AssertTrue(authors.ReviewCount + authors.UnknownCount > 0 && !authors.Details.Contains("Privateauthor") &&
                    !authors.Details.Contains("Confidential") && !authors.Details.Contains("SECRET"), "author information disclosed");
            });

            Run("Journal trial never issues unrelated default declaration or bibliography findings", () =>
            {
                var profile = Script("limit abstract_words 3");
                var exact = JournalTrial.Run(null, profile, "Abstract\nOne two three.\nIntroduction\nMore.", token);
                var excess = JournalTrial.Run(null, profile, "Abstract\nOne two three four.\nIntroduction\nMore.", token);
                AssertTrue(exact.UnknownCount == 0 && exact.ReviewCount == 0 &&
                    excess.UnknownCount == 0 && excess.ReviewCount == 1 && excess.Details.Contains("超出 1") &&
                    !excess.Details.Contains("关键词") && !excess.Details.Contains("参考文献"), "unexpected default checks");
                var other = JournalTrial.Run(null, profile, "摘要\n样稿的研究内容。\n引言\n正文。", token);
                AssertTrue(other.UnknownCount == 1 && other.Details.Contains("英文摘要"), "missing English abstract passed");
            });

            Run("Journal trial cancellation, exact character budget, unsupported field markers and bounded details", () =>
            {
                var profile = Script("require data");
                try { JournalTrial.Run(null, profile, "", new CancellationToken(true)); throw new Exception("not cancelled"); }
                catch (OperationCanceledException) { }
                foreach (var sample in new[] { null, " \r\n", "field\u0013code", "\0", "ADDIN ZOTERO_ITEM csl_citation {}",
                    "CSL_BIBLIOGRAPHY", "addin EN.CITE", new string('a', 50001) })
                {
                    try { JournalTrial.Run(null, profile, sample, token); throw new Exception("invalid text accepted"); }
                    catch (InvalidDataException) { }
                }
                var manual = new JournalStandard { Name = "Legacy" };
                for (int i = 0; i < 30; i++)
                    manual.Rules.Add(new JournalRule { Category = "Test", Source = "SECRET" + i, WholeWord = true });
                var sampleText = string.Join(" ", manual.Rules.Select(r => r.Source)).PadRight(JournalTrial.MaxCharacters);
                var result = JournalTrial.Run(null, manual, sampleText, token);
                AssertTrue(result.ReviewCount == 30 && result.UnknownCount == 0 && result.Details.Length <= 3000 &&
                    result.Details.Contains("另有 10 项") && !result.Details.Contains("SECRET"), "truncated counts or input leaked");
            });
        }
    }
}

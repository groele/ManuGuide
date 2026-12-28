using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionIdentityTests()
        {
            const string text = "Title\rAbstract\rOptical sample.\rKeywords: optics, film\rIntroduction\r" +
                "Earlier measurements [1].\rMethods\rWe studied a thin film.\rReferences\r[1] Example work.\r";
            const string source = "section \"PRIVATE_INTRO\" [\"Introduction\"]\nsection \"PRIVATE_METHOD\" [\"Methods\"]\n" +
                "sections ordered\nchecks configured\nlimit abstract_words 200\nlimit body_words 4500\ncitations numbered";
            var stamp = new DateTime(2026, 12, 27);
            SubmissionReport Check(string script, SubmissionReport prior = null, string body = text,
                bool blind = true, string id = "journal") =>
                SubmissionReport.Refresh(stamp, new List<SubmissionCheck> {
                    new SubmissionCheck(SubmissionLevel.Info, "文档批注", "未见批注。") },
                    body, CancellationToken.None, new JournalStandard {
                        Id = id, Name = "PRIVATE_JOURNAL", ScriptEnabled = true, RuleScript = script
                    }, blind, prior);
            Run("Submission IDs survive title edits, identical captions and row reordering", () =>
            {
                SubmissionCheck Row(string id, string title, string detail, int instance = 1) =>
                    new SubmissionCheck(SubmissionLevel.Review, title, detail, ruleId: id, instance: instance);
                SubmissionReport Build(params SubmissionCheck[] rows) =>
                    SubmissionReport.Build(stamp, rows.ToList(), text, CancellationToken.None);
                var initial = Build(Row("word.a", "相同标题", "A"), Row("word.b", "相同标题", "B"),
                    Row("word.b", "相同标题", "C", 2));
                var next = Build(Row("word.b", "已改名", "C", 2), Row("word.b", "已改名", "D"),
                    Row("word.a", "已改名", "A"));
                var diff = next.Compare(initial);
                AssertTrue(diff.Count == 1 && diff.Updated == 1 &&
                    diff.Groups.Single().Rows.Single().CheckId == "word.b.1", "wrong instance after display changes");
                var replacement = Build(Row("word.c", "相同标题", "A"), Row("word.b", "相同标题", "B"),
                    Row("word.b", "相同标题", "C", 2));
                var replaced = replacement.Compare(initial);
                AssertTrue(!replacement.SameSnapshot(initial) && replaced.Added == 1 && replaced.Missing == 1 &&
                    replaced.Updated == 0, "distinct rule silently replaced a previous one");
                try { Row("a\" onclick=\"", "invalid", "invalid"); throw new Exception("unsafe rule identifier"); }
                catch (ArgumentException) { }
            });
            Run("Submission blind HTML exports explicit rule IDs and masks unaudited dynamic fields", () =>
            {
                var result = Check(source, body: "Authors: PRIVATE_AUTHOR\rPRIVATE_EMAIL@example.org\r" + text);
                var rows = result.Groups.SelectMany(g => g.Rows).ToList();
                var html = result.ToHtml();
                AssertTrue(rows.All(x => !string.IsNullOrWhiteSpace(x.RuleId) && !x.RuleId.EndsWith(".other", StringComparison.Ordinal)) &&
                    rows.Select(x => x.CheckId).Distinct().Count() == rows.Count &&
                    rows.Any(x => x.RuleId == "blind.email") && rows.Any(x => x.RuleId == "length.words") &&
                    html.Contains("data-rule=\"section.required\" data-instance=\"2\"") &&
                    html.Contains("必需章节 1") && !html.Contains("PRIVATE") && !html.Contains("example.org"),
                    "unstable IDs or raw values exported");
                var untrusted = new SubmissionCheck(SubmissionLevel.Review, "PRIVATE_TITLE", "PRIVATE_DETAIL", "PRIVATE_TARGET");
                var custom = SubmissionReport.Create(stamp, new List<SubmissionCheck> { untrusted },
                    text, CancellationToken.None, null, true);
                var group = result.Groups.Single(g => g.Provider.Id == "structure.sections");
                AssertTrue(!custom.ToHtml().Contains("PRIVATE") && !group.ExportDetail(untrusted, true).Contains("PRIVATE") &&
                    group.ExportDetail(untrusted, false) == untrusted.Detail, "blind fallback exposed custom details");
            });
            Run("Submission module dependency reuse agrees with complete reanalysis", () =>
            {
                var initial = Check(source);
                AssertTrue(initial.Groups.Count == 7 && initial.Groups.All(g => g.Complete), "incomplete control sample");
                void Compare(string script, params string[] changed)
                {
                    var partial = Check(script, initial);
                    var full = Check(script);
                    AssertTrue(partial.SameSnapshot(full) && partial.ToHtml() == full.ToHtml() &&
                        partial.ReusedGroups == initial.Groups.Count - 1 - changed.Length,
                        "partial analysis disagrees with full evaluation");
                    foreach (var group in partial.Groups)
                    {
                        var old = initial.Groups.Single(g => g.Provider.Id == group.Provider.Id);
                        bool reuse = group.Provider.Source == SubmissionSource.VisibleText && !changed.Contains(group.Provider.Id);
                        AssertTrue(ReferenceEquals(group, old) == reuse, "wrong dependencies for " + group.Provider.Id);
                    }
                }
                Compare(source.Replace("200", "1"), "structure.summary");
                Compare(source.Replace("4500", "1"), "length.body");
                Compare(source + "\nscope exclude_methods", "length.body");
                Compare(source + "\nscope include_captions", "length.body");
                Compare(source.Replace("Introduction", "Background"), "structure.sections", "length.body");
                Compare(source.Replace("sections ordered\n", ""), "structure.sections");
                Compare(source.Replace("checks configured", "require funding"), "structure.summary");
                Compare(source.Replace("200", "0200") + "\n# editorial note");
                Compare(source.Replace("limit abstract_words 200\nlimit body_words 4500",
                    "limit body_words 4500\nlimit abstract_words 200"));
            });
            Run("Submission reuse rejects changed identity, citation mode, blind mode, script state or exact text", () =>
            {
                var prior = Check(source);
                AssertTrue(Check(source, prior, id: "other").ReusedGroups == 0 &&
                    Check(source, prior, blind: false).ReusedGroups == 0 &&
                    Check(source.Replace("numbered", "manual"), prior).ReusedGroups == 0 &&
                    Check(source, prior, body: text.Replace("film", "foil")).ReusedGroups == 0 &&
                    Check(source, prior, body: null).ReusedGroups == 0, "stale scope or manuscript data");
                var disabled = new JournalStandard { Id = "journal", Name = "PRIVATE_JOURNAL", RuleScript = source };
                AssertTrue(SubmissionReport.Refresh(stamp, new List<SubmissionCheck>(), text, CancellationToken.None,
                    disabled, true, prior).ReusedGroups == 0, "disabled script reused prior checks");
                var provider = new SubmissionProvider("test.future", 1, "future", SubmissionSource.VisibleText,
                    SubmissionDisclosure.Summary, null, (p, b) => true, (body, p, token) => null);
                var policy = new SubmissionPolicy();
                string before = provider.PolicyInputs(policy);
                policy.Add("limit", "abstract_words", "2", 1);
                AssertTrue(provider.PolicyInputs(policy) != before, "unspecified dependencies bypassed policy change");
            });
        }
    }
}

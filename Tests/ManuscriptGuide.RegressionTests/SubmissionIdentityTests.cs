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
            Run("Blind screening recognizes typeset ORCID and bracketed mail without retaining contact data", () =>
            {
                var body = "Abstract\r" + string.Concat(Enumerable.Repeat("Measurements.\r", 35));
                foreach (var contact in new[] { "E-mail: PRIVATE_A ＠ example．org", "邮箱：PRIVATE_A（at）example（dot）org",
                    "PRIVATE_A [AT] dept [dot] example.org", "PRIVATE_A (at) sample (dot) org", "a@b.co" })
                {
                    var rows = SubmissionBlind.InspectBlindText(body + contact, CancellationToken.None);
                    AssertTrue(rows.Single(x => x.RuleId == "blind.email").Level == SubmissionLevel.Attention &&
                        rows.All(x => x.Target == null && !x.Detail.Contains("PRIVATE") && !x.Detail.Contains("example")),
                        "missed mail variant or disclosed the input");
                }
                foreach (var id in new[] { "https://orcid.org/0000‑0002‑1825‑0097", "ORCID iD：0000 0002 1825 0097",
                    "作者ORCID：0000–0002–1825–0097", "ORCID: 0000000218250097", "orcid.org/0000−0002−1825−0097" })
                {
                    var rows = SubmissionBlind.InspectBlindText(body + id, CancellationToken.None);
                    AssertTrue(rows.Single(x => x.RuleId == "blind.orcid").Level == SubmissionLevel.Attention &&
                        rows.All(x => x.Target == null && !x.Detail.Contains("1825")), "missed typeset ORCID or disclosed it");
                }
                var html = Check(source, body: "PRIVATE_EMAIL [at] example [dot] org\rORCID: 0000‑0002‑1825‑0097\r" + text).ToHtml();
                AssertTrue(html.Contains("blind.email") && html.Contains("blind.orcid") && !html.Contains("PRIVATE") &&
                    !html.Contains("example") && !html.Contains("1825"), "contact included in a blind report");
            });
            Run("Blind screening respects complete review placeholders and avoids weak or cross-paragraph identity matches", () =>
            {
                foreach (var omitted in new[] { "Authors: [Removed for peer review]", "Affiliations: withheld for double-blind review.",
                    "Corresponding author: [Anonymised for blind review]", "通信作者：已匿名处理", "作者单位：【已脱敏】。",
                    "https://notorcid.org/0000-0002-1825-0097", "0000‑0002‑1825‑0097", "Samples [at] 300 K.",
                    "Results\nPRIVATE [at]\nexample.org", "ORCID: 0000‑0002\r1825‑0097",
                    "Introduction\rReferences\rPRIVATE ＠ example.org\rORCID iD：0000 0002 1825 0097" })
                {
                    var rows = SubmissionBlind.InspectBlindText(omitted, CancellationToken.None);
                    AssertTrue(rows.All(x => x.Level == SubmissionLevel.Info), "weak or masked identity flagged");
                }
                foreach (var value in new[] { "Author: [removed for peer review], PRIVATE_AUTHOR", "作者：【已匿名处理】、PRIVATE_AUTHOR" })
                    AssertTrue(SubmissionBlind.InspectBlindText(value, CancellationToken.None)
                        .Any(x => x.RuleId == "blind.affiliation"), "partial disclosure hidden by an anonymous label");
            });
            Run("Header and footer identity checks keep independent scope beyond headings and title-page limits", () =>
            {
                string body = "References\n" + string.Concat(Enumerable.Repeat("Page 4\n", 32)) +
                    "Department of Materials, PRIVATE University\rPRIVATE_EMAIL ＠ example.org\nORCID: 0000‑0002‑1825‑0097";
                var rows = SubmissionBlind.InspectStory(body, CancellationToken.None);
                AssertTrue(rows.Count == 3 && rows.Any(x => x.RuleId == "blind.affiliation") &&
                    rows.Any(x => x.RuleId == "blind.email") && rows.Any(x => x.RuleId == "blind.orcid") &&
                    rows.All(x => x.Target == null && !x.Detail.Contains("PRIVATE") && !x.Detail.Contains("1825")),
                    "story boundary leaked or hid a signal");
                AssertTrue(SubmissionBlind.InspectStory("", CancellationToken.None).Count == 0 &&
                    SubmissionBlind.InspectStory("Page 1 of 3", CancellationToken.None).Count == 0 &&
                    SubmissionBlind.InspectStory(new string('x', 16385), CancellationToken.None)
                        .Single().Level == SubmissionLevel.Unknown, "empty story or oversize boundary");
                try { SubmissionBlind.InspectStory("Page 1", new CancellationToken(true)); throw new Exception("cancel ignored"); }
                catch (OperationCanceledException) { }
            });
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

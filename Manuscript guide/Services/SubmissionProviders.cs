using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal enum SubmissionSource { Word, VisibleText, Manual }
    internal enum SubmissionDisclosure { Summary, SectionLabels }

    // These descriptors are immutable and built into the add-in. Never accept
    // executable delegates, type names or registration order from a journal.
    internal sealed class SubmissionProvider
    {
        internal string Id { get; }
        internal int Revision { get; }
        internal string Name { get; }
        internal SubmissionSource Source { get; }
        internal SubmissionDisclosure Disclosure { get; }
        internal string InactiveReason { get; }
        internal Func<SubmissionPolicy, bool, bool> Enabled { get; }
        internal Func<string, SubmissionPolicy, CancellationToken, List<SubmissionCheck>> Inspect { get; }
        internal Func<SubmissionPolicy, string> PolicyInputs { get; }

        internal SubmissionProvider(string id, int revision, string name, SubmissionSource source,
            SubmissionDisclosure disclosure, string inactiveReason, Func<SubmissionPolicy, bool, bool> enabled,
            Func<string, SubmissionPolicy, CancellationToken, List<SubmissionCheck>> inspect,
            Func<SubmissionPolicy, string> policyInputs = null)
        {
            if (string.IsNullOrWhiteSpace(id) || id.Length > 64 || id[0] < 'a' || id[0] > 'z' ||
                id.Any(c => !(c >= 'a' && c <= 'z' || c >= '0' && c <= '9' || c == '.' || c == '-')) ||
                revision < 1 || string.IsNullOrWhiteSpace(name) || enabled == null ||
                !Enum.IsDefined(typeof(SubmissionSource), source) ||
                !Enum.IsDefined(typeof(SubmissionDisclosure), disclosure) ||
                (source == SubmissionSource.Word) != (inspect == null))
                throw new ArgumentException("无效的投稿核验模块。");
            Id = id;
            Revision = revision;
            Name = name;
            Source = source;
            Disclosure = disclosure;
            InactiveReason = inactiveReason;
            Enabled = enabled;
            Inspect = inspect;
            // Extensions without an explicit dependency list must invalidate on any policy change.
            PolicyInputs = policyInputs ?? (p => p.Signature);
        }

        internal bool Matches(SubmissionProvider other) =>
            other != null && Id == other.Id && Revision == other.Revision && Source == other.Source &&
            Disclosure == other.Disclosure;
    }

    internal static class SubmissionProviders
    {
        internal static readonly SubmissionProvider Host = new SubmissionProvider(
            "word.file", 3, "Word 文件", SubmissionSource.Word, SubmissionDisclosure.Summary, null, (p, b) => true, null);

        internal static readonly IReadOnlyList<SubmissionProvider> Catalog = Validate(new[] {
            Host,
            new SubmissionProvider("privacy.blind", 2, "双盲线索", SubmissionSource.VisibleText,
                SubmissionDisclosure.Summary, "未开启双盲核验", (p, b) => b,
                (text, p, token) => SubmissionBlind.InspectBlindText(text, token), p => string.Empty),
            new SubmissionProvider("structure.sections", 2, "稿件章节", SubmissionSource.VisibleText,
                SubmissionDisclosure.SectionLabels, "未设置必需章节", (p, b) => p.Sections.Count > 0,
                SubmissionSections.Inspect, p => p.SectionInputs),
            new SubmissionProvider("structure.summary", 2, "摘要与声明", SubmissionSource.VisibleText,
                SubmissionDisclosure.Summary, null, (p, b) => true,
                InspectSummary, p => p.SummaryInputs + ":" + (p.StudyFactors.TryGetValue("data", out var data) ? data : "")),
            new SubmissionProvider("declarations.conditional", 2, "条件声明", SubmissionSource.VisibleText,
                SubmissionDisclosure.Summary, null, (p, b) => p.HasStudy,
                ConditionalDeclarations.Inspect, p => p.StudyInputs + (p.RequireData ? ":1" : ":0")),
            new SubmissionProvider("length.body", 3, "正文篇幅", SubmissionSource.VisibleText,
                SubmissionDisclosure.Summary, "未设置正文上限", (p, b) => p.MeasureBody,
                SubmissionLength.Inspect, p => p.LengthInputs),
            new SubmissionProvider("text.readiness", 1, "交稿残留", SubmissionSource.VisibleText,
                SubmissionDisclosure.Summary, null, (p, b) => true,
                (text, p, token) => SubmissionReadiness.Inspect(text, token), p => string.Empty),
            new SubmissionProvider("citations.numbered", 1, "参考文献编号", SubmissionSource.VisibleText,
                SubmissionDisclosure.Summary, null, (p, b) => p.Citations == CitationMode.Numbered,
                (text, p, token) => SubmissionReferences.InspectCancellable(text, token), p => string.Empty),
            new SubmissionProvider("citations.author-year", 1, "作者年份引文", SubmissionSource.VisibleText,
                SubmissionDisclosure.Summary, null, (p, b) => p.Citations == CitationMode.AuthorYear,
                (text, p, token) => SubmissionAuthorYear.Inspect(text, token), p => string.Empty),
            new SubmissionProvider("citations.manual", 1, "参考文献", SubmissionSource.Manual,
                SubmissionDisclosure.Summary, null, (p, b) => p.Citations == CitationMode.Manual,
                (text, p, token) => new List<SubmissionCheck>
                {
                    new SubmissionCheck(SubmissionLevel.Unknown, "引文与文献对应",
                        "本方案指定人工核对。请确认正文引用、文末条目和标识符，当前未执行自动比对。", ruleId: "citations.manual.review")
                })
        });

        private static List<SubmissionCheck> InspectSummary(string text, SubmissionPolicy policy, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var rows = SubmissionStructure.Inspect(text, policy);
            // The stricter data check owns an affirmative study factor. Explicitly
            // required data still needs a check if applicability is disputed.
            if (policy.StudyFactors.TryGetValue("data", out var value) && (!policy.RequireData || value == "yes"))
                rows.RemoveAll(row => row.RuleId == "statement.data");
            return rows;
        }

        internal static IReadOnlyList<SubmissionProvider> Validate(IEnumerable<SubmissionProvider> entries)
        {
            var list = entries.ToList();
            var ids = new HashSet<string>(StringComparer.Ordinal);
            if (list.Count == 0 || list.Any(p => p == null || !ids.Add(p.Id)) ||
                list[0] != Host || list.Count(p => p.Source == SubmissionSource.Word) != 1)
                throw new ArgumentException("投稿核验模块必须有唯一标识和唯一的 Word 文件入口。");
            return list.AsReadOnly();
        }

        internal static IEnumerable<SubmissionProvider> For(SubmissionPolicy policy, bool blind)
        {
            foreach (var item in Catalog)
                if (item.Source != SubmissionSource.Word && item.Enabled(policy, blind)) yield return item;
        }
    }
}

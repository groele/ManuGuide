using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Keys contain potentially private data. They exist only during one comparison.
    // The returned delta retains counts, display annotations and fixed, safe labels.
    internal sealed class JournalTrialDelta
    {
        internal int Added { get; private set; }
        internal int Continuing { get; private set; }
        internal int Cleared { get; private set; }
        internal int Outside { get; private set; }
        internal int Indeterminate { get; private set; }
        private readonly List<string> annotations = new List<string>();
        private readonly List<string> previous = new List<string>();

        internal string Summary => $"新增待确认 {Added} · 仍需确认 {Continuing} · 不再触发 {Cleared}" +
            $" · 范围变更 {Outside} · 不可判定 {Indeterminate}";

        internal string Context
        {
            get
            {
                if (Cleared + Outside == 0) return "";
                string extra = Cleared + Outside > previous.Count ? " 等" : "";
                return "对照原方案　" + string.Join("、", previous) + extra +
                    "。样稿未改动，范围变更含停用、移除和条件变化。";
            }
        }

        internal string Annotate(int index, string line) => annotations[index] + line;

        internal sealed class Observation
        {
            internal string Group, Key, Caption;
            internal SubmissionLevel Level;
            internal bool Pending => Level == SubmissionLevel.Review || Level == SubmissionLevel.Attention;
        }

        internal sealed class Trace
        {
            internal readonly List<Observation> Items = new List<Observation>();
            internal readonly HashSet<string> Incomplete = new HashSet<string>(StringComparer.Ordinal);

            internal void Record(string group, string key, SubmissionLevel level, string caption = "")
            {
                Items.Add(new Observation { Group = group, Key = group + "\0" + key, Level = level, Caption = caption });
            }

            internal void Unknown(string group, string key, bool incomplete = false)
            {
                if (incomplete) Incomplete.Add(group);
                Record(group, key, SubmissionLevel.Unknown);
            }

            internal void Term(JournalRule rule, string caption)
            {
                // Ignore display-only category / note, repair grants, provenance, rule IDs
                // and source line numbers. The formatting check is independent of the text.
                string source = rule.MatchCase ? rule.Source : rule.Source.ToUpperInvariant();
                Record("terms", (rule.MatchCase ? "C" : "I") + (rule.WholeWord ? "W" : "P") +
                    source + "\0" + rule.Replacement, SubmissionLevel.Review, caption);
            }

            private static string SectionKey(SubmissionSection section) => string.Join("\0",
                section.Aliases.Select(SubmissionSections.Normalize).OrderBy(s => s, StringComparer.Ordinal));

            internal void Policy(SubmissionProvider provider, SubmissionPolicy policy, SubmissionCheck row, string caption)
            {
                string key = row.CheckId;
                if (row.RuleId == "section.required")
                    key = "section.required\0" + SectionKey(policy.Sections[row.Instance - 1]);
                else if (row.RuleId == "section.order")
                    key += "\0" + string.Join("\n", policy.Sections.Select(SectionKey));
                else if (provider.Id == "declarations.conditional" && row.Level == SubmissionLevel.Info &&
                    row.RuleId != null && row.RuleId.StartsWith("declaration.", StringComparison.Ordinal) &&
                    policy.StudyFactors.TryGetValue(row.RuleId.Substring("declaration.".Length), out var choice) &&
                    choice == "no")
                    return; // An explicit opt-out is not evidence that the manuscript passed.
                if (row.Level == SubmissionLevel.Unknown && row.RuleId?.EndsWith(".scope", StringComparison.Ordinal) == true)
                    Incomplete.Add(provider.Id);
                Record(provider.Id, key, row.Level, caption);
            }
        }

        // A rule may occur more than once. Consume one prior observation per match.
        // Unavailable evidence is not a pass. Only a positive result for the same
        // check can retire a finding. An absent or disabled rule is a scope change.
        internal static JournalTrialDelta Compare(Trace current, Trace candidate, CancellationToken token)
        {
            var result = new JournalTrialDelta();
            var byKey = new Dictionary<string, Queue<Observation>>(StringComparer.Ordinal);
            foreach (var old in current.Items)
            {
                token.ThrowIfCancellationRequested();
                if (!byKey.TryGetValue(old.Key, out var queue))
                    byKey.Add(old.Key, queue = new Queue<Observation>());
                queue.Enqueue(old);
            }
            foreach (var next in candidate.Items)
            {
                token.ThrowIfCancellationRequested();
                var old = byKey.TryGetValue(next.Key, out var q) && q.Count != 0 ? q.Dequeue() : null;
                if (next.Level == SubmissionLevel.Unknown || old?.Level == SubmissionLevel.Unknown ||
                    old == null && next.Pending && current.Incomplete.Contains(next.Group))
                {
                    ++result.Indeterminate;
                    if (next.Pending) result.annotations.Add("对照未核验 · ");
                }
                else if (next.Pending)
                {
                    if (old?.Pending == true) { ++result.Continuing; result.annotations.Add("保留 · "); }
                    else { ++result.Added; result.annotations.Add("新增 · "); }
                }
                else if (old?.Pending == true)
                    result.Retire(old, true);
            }
            foreach (var old in byKey.Values.SelectMany(q => q))
            {
                token.ThrowIfCancellationRequested();
                if (old.Level == SubmissionLevel.Unknown || old.Pending && candidate.Incomplete.Contains(old.Group))
                    ++result.Indeterminate;
                else if (old.Pending)
                    result.Retire(old, false);
            }
            return result;
        }

        private void Retire(Observation old, bool positive)
        {
            if (positive) ++Cleared;
            else ++Outside;
            if (previous.Count < 3) previous.Add(old.Caption + (positive ? "（不再触发）" : "（范围变更）"));
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using System.Runtime.CompilerServices;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public sealed class JournalScanner : ISpecializedScanner
    {
        public string ModuleType => "custom";

        public List<IssueItem> Scan(Word.Document doc)
        {
            var issues = new List<IssueItem>();
            DocumentScanContext.CheckCancellation();
            var journal = JournalStandards.ActiveForScan(SettingsManager.Current);
            if (journal?.Rules == null || journal.Rules.Count == 0) return issues;
            string text = DocumentScanContext.GetText(doc);
            if (string.IsNullOrEmpty(text)) return issues;
            var context = DocumentScanContext.Current;

            var snapshot = context?.Snapshot;
            var conflicts = Conflicts(journal, ById(journal));
            int priorSkips = DocumentScanContext.GetStatsSnapshot(ModuleType).ResultBudgetSkipCount;
            bool hasStyles = snapshot != null && snapshot.IsComplete && snapshot.Italics != null &&
                (snapshot.Features & SnapshotFeatures.Italics) != 0 &&
                (snapshot.FormattingScope == null || snapshot.FormattingScope == "all" ||
                    snapshot.FormattingScope == ModuleType);
            foreach (var match in Matches(text, DocumentScanContext.GetScannableSpans(text), journal,
                false, hasStyles, DocumentScanContext.CurrentToken))
            {
                var entry = match.Entry;
                var rule = entry.Rule;
                int start = match.Start, stop = match.End;
                if (!DocumentScanContext.IntersectsScope(start, stop)) continue;
                // A requested text edit always carries the target font, even when the
                // original already has that font. A style-only edit needs positive evidence.
                if (entry.StyleOnly && (rule.Italic == true
                    ? snapshot.Italics.IsSpanFullyCovered(start, stop)
                    : !snapshot.Italics.HasAnyFormatting(start, stop))) continue;
                if (entry.Exhausted && !snapshot.ProtectedRanges.Intersects(snapshot.ContentStart + start, snapshot.ContentStart + stop))
                {
                    entry.Omitted++;
                    continue;
                }
                string original = text.Substring(start, stop - start);
                var item = IssueMatchFactory.Create(doc, text, ModuleType, rule.Id, start,
                    original.Length, original, entry.StyleOnly ? original : entry.Replacement, entry.Description);
                if (item == null)
                {
                    // Only a confirmed, permanent budget skip permits counting future
                    // matches without allocating strings, contexts and issue records.
                    if (snapshot != null)
                    {
                        // The shared stats dictionary is also updated by parallel scanners.
                        int now = DocumentScanContext.GetStatsSnapshot(ModuleType).ResultBudgetSkipCount;
                        entry.Exhausted = now > priorSkips;
                        priorSkips = now;
                    }
                    continue;
                }
                item.RuleTitle = rule.Category;
                item.RuleId = "custom." + rule.Category;
                item.MatchReason = entry.Description;
                item.JournalItalic = rule.Italic;
                item.JournalRuleStamp = Stamp(journal, rule, item);
                Verify(item, journal, rule, conflicts);
                issues.Add(item);
            }
            return issues;
        }

        internal static IEnumerable<SnapshotTextSpan> ItalicCandidates(string text,
            IReadOnlyList<SnapshotTextSpan> spans, PluginSettings settings, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var journal = JournalStandards.ActiveForScan(settings);
            if (journal?.Rules == null || spans == null || string.IsNullOrEmpty(text)) yield break;
            foreach (var match in Matches(text, spans, journal, true, true, token))
                yield return new SnapshotTextSpan { Start = match.Start, End = match.End };
        }

        internal static IEnumerable<(int Start, int End, JournalRule Rule, bool Preferred)> PrecedenceCandidates(
            string text, IReadOnlyList<SnapshotTextSpan> spans, PluginSettings settings, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var journal = JournalStandards.ActiveForScan(settings);
            if (journal?.Rules == null || spans == null || string.IsNullOrEmpty(text)) yield break;
            foreach (var match in Matches(text, spans, journal, false, true, token, true))
                yield return (match.Start, match.End, match.Entry.Rule, match.Entry.Preferred);
        }

        // Snapshot planning and diagnostics share the exact same candidates. A partial
        // font index may only be queried for positions returned by the planning pass.
        private static IEnumerable<(PhraseRule Entry, int Start, int End)> Matches(string text,
            IReadOnlyList<SnapshotTextSpan> spans, JournalStandard journal, bool probe, bool hasStyles,
            CancellationToken token, bool includePreferred = false)
        {
            var rules = ById(journal);
            var phrases = new Dictionary<string, List<PhraseRule>>(StringComparer.OrdinalIgnoreCase);
            void Register(PhraseRule entry)
            {
                string term = entry.Needle.Trim();
                if (!phrases.TryGetValue(term, out var list))
                    phrases.Add(term, list = new List<PhraseRule>());
                list.Add(entry);
            }

            foreach (var rule in journal.Rules)
            {
                token.ThrowIfCancellationRequested();
                DocumentScanContext.CheckCancellation();
                if (!Usable(rule) || rules[rule.Id] == null ||
                    (rule.Italic.HasValue ? !hasStyles : probe)) continue;
                Register(new PhraseRule(journal, rule, false));
                if ((includePreferred || rule.Italic.HasValue) && Safe(rule.Replacement))
                    Register(new PhraseRule(journal, rule, true));
            }
            if (phrases.Count == 0) yield break;
            var matcher = MultiPatternTextMatcher.Build(phrases.Keys, false, token);
            foreach (var span in spans)
            {
                int first = Math.Max(0, span.Start), end = Math.Min(span.End, text.Length);
                if (end <= first) continue;
                foreach (var hit in matcher.FindInRange(text, first, end, token))
                {
                    int emittedLine = 0, emittedStart = -1, emittedEnd = -1;
                    foreach (var entry in phrases[hit.Term])
                    {
                        token.ThrowIfCancellationRequested();
                        DocumentScanContext.CheckCancellation();
                        int start = hit.Start - entry.LeadingSpaces;
                        if (start < first || entry.Needle.Length > end - start) continue;
                        int stop = start + entry.Needle.Length;
                        if (string.Compare(text, start, entry.Needle, 0, entry.Needle.Length, entry.Comparison) != 0 ||
                            (entry.Rule.WholeWord && !Whole(text, start, stop)) ||
                            entry.CoveredByAlternative(text, start, first, end)) continue;
                        // Many variants can have the same preferred spelling.
                        // A single script statement owns its preferred font once,
                        // after applying each source's alternative and boundaries.
                        if (entry.Preferred && entry.Rule.ScriptLine != 0)
                        {
                            if (entry.Rule.ScriptLine == emittedLine && start == emittedStart && stop == emittedEnd) continue;
                            emittedLine = entry.Rule.ScriptLine;
                            emittedStart = start;
                            emittedEnd = stop;
                        }
                        yield return (entry, start, stop);
                    }
                }
            }
            foreach (var group in phrases.Values)
                foreach (var entry in group)
                    if (entry.Omitted > 0)
                        DocumentScanContext.RecordOmittedCandidates("custom", entry.Rule.Id, entry.Omitted);
        }

        private static StringComparison SourceComparison(JournalRule rule) =>
            rule.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;

        // A case-only standard requires exact spelling. Sentence-initial capitalization
        // must not turn "Thin film" into "Thin thin film".
        private static StringComparison PreferredComparison(JournalRule rule) =>
            rule.Replacement.Length > rule.Source.Length ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

        private sealed class PhraseRule
        {
            internal readonly JournalRule Rule;
            internal readonly int LeadingSpaces;
            internal readonly string Needle, Replacement, Description;
            internal readonly StringComparison Comparison;
            internal readonly bool StyleOnly, Preferred;
            internal bool Exhausted;
            internal int Omitted;
            private readonly List<int> offsets = new List<int>();
            private readonly string alternative;
            private readonly StringComparison alternativeComparison;

            internal PhraseRule(JournalStandard journal, JournalRule rule, bool preferred)
            {
                Rule = rule;
                Preferred = preferred;
                Replacement = Safe(rule.Replacement) ? rule.Replacement : "";
                Needle = preferred ? Replacement : rule.Source;
                StyleOnly = rule.Italic.HasValue && (preferred || Replacement.Length == 0);
                LeadingSpaces = Needle.Length - Needle.TrimStart().Length;
                Comparison = preferred ? PreferredComparison(rule) : SourceComparison(rule);
                string note = string.IsNullOrWhiteSpace(rule.Note)
                    ? (Replacement.Length == 0 && !rule.Italic.HasValue ? "请按此规范人工核对。" : "请核对期刊要求的写法。")
                    : rule.Note.Trim();
                Description = journal.Name + " · " + rule.Category + "　" + note +
                    (rule.Italic.HasValue ? (rule.Italic.Value ? "　应使用斜体。" : "　应使用正体。") : "");
                // Exclude "film" inside "thin film" in either direction. Only the
                // longer phrase owns the edit. Equal spellings prefer the style check.
                alternative = preferred ? rule.Source : Replacement;
                if (alternative.Length < Needle.Length || (preferred && alternative.Length == Needle.Length)) return;
                alternativeComparison = preferred ? SourceComparison(rule) : PreferredComparison(rule);
                for (int i = 0; i <= alternative.Length - Needle.Length; ++i)
                    if (string.Compare(alternative, i, Needle, 0, Needle.Length,
                        StringComparison.OrdinalIgnoreCase) == 0) offsets.Add(i);
            }

            internal bool CoveredByAlternative(string text, int start, int first, int end)
            {
                foreach (int offset in offsets)
                {
                    int pos = start - offset;
                    if (pos >= first && alternative.Length <= end - pos &&
                        (!Rule.WholeWord || Whole(text, pos, pos + alternative.Length)) &&
                        string.Compare(text, pos, alternative, 0, alternative.Length, alternativeComparison) == 0)
                        return true;
                }
                return false;
            }
        }

        private static Dictionary<string, JournalRule> ById(JournalStandard journal)
        {
            var result = new Dictionary<string, JournalRule>(StringComparer.Ordinal);
            if (journal?.Rules != null)
                foreach (var rule in journal.Rules)
                {
                    if (string.IsNullOrWhiteSpace(rule?.Id)) continue;
                    result[rule.Id] = result.ContainsKey(rule.Id) ? null : rule;
                }
            return result;
        }

        // Already-correct text generates no finding. A positional overlap check
        // alone cannot detect PL → pl → PL or opposite requests for the same font.
        // Build the rule graph once per settings snapshot, never once per finding.
        private static readonly ConditionalWeakTable<JournalStandard, PolicyCache> Policies =
            new ConditionalWeakTable<JournalStandard, PolicyCache>();

        private sealed class PolicyCache
        {
            private JournalRule[] saved;
            private HashSet<string> conflicts;

            internal HashSet<string> Get(JournalStandard journal, Dictionary<string, JournalRule> rules)
            {
                lock (this)
                {
                    if (MatchesSaved(journal.Rules)) return conflicts;
                    var next = FindConflicts(rules);
                    saved = journal.Rules.ConvertAll(r => r?.Copy()).ToArray();
                    return conflicts = next;
                }
            }

            // An editor or an import can also mutate an existing settings object.
            private bool MatchesSaved(List<JournalRule> rules)
            {
                if (saved == null || saved.Length != rules.Count) return false;
                for (int i = 0; i < saved.Length; i++)
                {
                    var a = saved[i];
                    var b = rules[i];
                    if (a == null || b == null) { if (a != b) return false; continue; }
                    if (a.Id != b.Id || a.Category != b.Category || a.Enabled != b.Enabled ||
                        a.Source != b.Source || a.Replacement != b.Replacement || a.Italic != b.Italic ||
                        a.MatchCase != b.MatchCase || a.WholeWord != b.WholeWord || a.AllowFix != b.AllowFix)
                        return false;
                }
                return true;
            }
        }

        private static HashSet<string> Conflicts(JournalStandard journal, Dictionary<string, JournalRule> rules) =>
            journal?.Rules == null ? null : Policies.GetValue(journal, _ => new PolicyCache()).Get(journal, rules);

        // Preview uses the same conflict policy as review without opening a Word document.
        internal static Predicate<string> PreviewConflicts(IEnumerable<JournalRule> rows)
        {
            var journal = new JournalStandard { Rules = new List<JournalRule>(rows) };
            return FindConflicts(ById(journal)).Contains;
        }

        private static HashSet<string> FindConflicts(Dictionary<string, JournalRule> rules)
        {
            var blocked = new HashSet<string>(StringComparer.Ordinal);
            var sources = new Dictionary<string, List<JournalRule>>(StringComparer.OrdinalIgnoreCase);
            var styles = new Dictionary<string, List<(JournalRule Rule, string Text, StringComparison Comparison)>>(StringComparer.OrdinalIgnoreCase);
            foreach (var rule in rules.Values)
            {
                DocumentScanContext.CheckCancellation();
                if (!Usable(rule) || !rule.AllowFix) continue;
                if (Safe(rule.Replacement) && (rule.Source != rule.Replacement || !rule.MatchCase))
                {
                    if (!sources.TryGetValue(rule.Source, out var group))
                        sources.Add(rule.Source, group = new List<JournalRule>());
                    foreach (var other in group)
                    {
                        // Distinct case-sensitive abbreviations (US vs us) and distinct
                        // boundary policies remain subject to per-position review.
                        if (rule.MatchCase != other.MatchCase || rule.WholeWord != other.WholeWord ||
                            !string.Equals(rule.Source, other.Source, SourceComparison(rule)) ||
                            rule.Replacement == other.Replacement) continue;
                        blocked.Add(rule.Id);
                        blocked.Add(other.Id);
                    }
                    group.Add(rule);
                }
                if (!rule.Italic.HasValue) continue;
                string phrase = Safe(rule.Replacement) ? rule.Replacement : rule.Source;
                var comparison = Safe(rule.Replacement) ? PreferredComparison(rule) : SourceComparison(rule);
                if (!styles.TryGetValue(phrase, out var targets))
                    styles.Add(phrase, targets = new List<(JournalRule, string, StringComparison)>());
                foreach (var other in targets)
                {
                    if (rule.Italic == other.Rule.Italic) continue;
                    if (comparison == StringComparison.Ordinal && other.Comparison == StringComparison.Ordinal &&
                        phrase != other.Text) continue;
                    blocked.Add(rule.Id);
                    blocked.Add(other.Rule.Id);
                }
                targets.Add((rule, phrase, comparison));
            }

            // Tarjan's strongly connected components. A one-way chain A → B → C
            // may be intentional. Only mark components with an actual return path.
            var order = new Dictionary<JournalRule, int>();
            var low = new Dictionary<JournalRule, int>();
            var stack = new Stack<JournalRule>();
            var active = new HashSet<JournalRule>();
            void Visit(JournalRule rule)
            {
                DocumentScanContext.CheckCancellation();
                low[rule] = order[rule] = order.Count;
                stack.Push(rule);
                active.Add(rule);
                if (sources.TryGetValue(rule.Replacement, out var next))
                {
                    foreach (var other in next)
                    {
                        if (rule.Replacement == other.Replacement ||
                            !string.Equals(rule.Replacement, other.Source, SourceComparison(other))) continue;
                        if (!order.ContainsKey(other))
                        {
                            Visit(other);
                            low[rule] = Math.Min(low[rule], low[other]);
                        }
                        else if (active.Contains(other)) low[rule] = Math.Min(low[rule], order[other]);
                    }
                }
                if (low[rule] != order[rule]) return;
                bool cyclic = stack.Peek() != rule;
                JournalRule node;
                do
                {
                    node = stack.Pop();
                    active.Remove(node);
                    if (cyclic) blocked.Add(node.Id);
                } while (node != rule);
            }
            foreach (var group in sources.Values)
                foreach (var rule in group)
                    if (!order.ContainsKey(rule)) Visit(rule);
            return blocked;
        }

        internal static Action<IssueItem> Reviewer()
        {
            var journal = JournalStandards.ActiveForScan(SettingsManager.Current);
            var rules = ById(journal);
            var conflicts = Conflicts(journal, rules);
            return item =>
            {
                rules.TryGetValue(item.Subtype ?? "", out var rule);
                Verify(item, journal, rule, conflicts);
            };
        }

        // The identity travels with a cached finding. The same rule ID in another
        // journal or a changed matching option must never authorize an old edit.
        private static string Stamp(JournalStandard journal, JournalRule rule, IssueItem item) =>
            string.Join("\u001F", journal.Id, journal.Name, rule.Id, rule.Category, rule.Source,
                rule.Replacement ?? "", rule.Note ?? "", rule.MatchCase ? "1" : "0", rule.WholeWord ? "1" : "0",
                rule.AllowFix ? "1" : "0", rule.Italic?.ToString() ?? "", item.OriginalText, item.RecommendFix);

        private static bool SupportedEdit(IssueItem item, JournalRule rule)
        {
            if (item.JournalItalic != rule.Italic || !Safe(item.OriginalText) ||
                item.Start < 0 || item.End - item.Start != item.OriginalText.Length) return false;
            if (rule.Italic.HasValue && Safe(rule.Replacement) &&
                string.Equals(rule.Replacement, item.OriginalText, PreferredComparison(rule)))
                return item.RecommendFix == item.OriginalText;
            string expected = Safe(rule.Replacement) ? rule.Replacement : (rule.Italic.HasValue ? item.OriginalText : "");
            return item.RecommendFix == expected && string.Equals(rule.Source, item.OriginalText, SourceComparison(rule));
        }

        private static void Verify(IssueItem item, JournalStandard journal, JournalRule rule, HashSet<string> conflicts)
        {
            item.CanAutoFix = false;
            item.JournalConflict = false;
            if (journal == null || string.IsNullOrWhiteSpace(journal.Id) || !Usable(rule) ||
                item.RuleId != "custom." + rule.Category || item.RuleTitle != rule.Category ||
                item.JournalRuleStamp != Stamp(journal, rule, item) || !SupportedEdit(item, rule))
                item.AutoFixReason = "期刊或规范已变化，请重新检查后再修改。";
            else if (!rule.Italic.HasValue && (!Safe(rule.Replacement) || item.OriginalText == rule.Replacement))
                item.AutoFixReason = "此项仅作提示，请在原文中核对。";
            else if (conflicts.Contains(rule.Id))
            {
                item.JournalConflict = true;
                item.AutoFixReason = "此规则与同一期刊的其他规则要求相反，或存在循环替换。请人工核对并调整规则。";
            }
            else if (!rule.AllowFix)
                item.AutoFixReason = "该规范未启用自动修改，请人工核对建议写法。";
            else
            {
                item.CanAutoFix = true;
                item.AutoFixReason = null;
            }
        }

        private static bool Usable(JournalRule rule) =>
            rule != null && rule.Enabled && !string.IsNullOrWhiteSpace(rule.Id) &&
            !string.IsNullOrWhiteSpace(rule.Category) && Safe(rule.Source) &&
            (!rule.Italic.HasValue || string.IsNullOrEmpty(rule.Replacement) || Safe(rule.Replacement));

        private static bool Safe(string value)
        {
            if (string.IsNullOrWhiteSpace(value) || value.Length > 512) return false;
            foreach (char c in value)
                if (char.IsControl(c) || char.IsSurrogate(c) || c == '\u2028' || c == '\u2029' ||
                    char.GetUnicodeCategory(c) == UnicodeCategory.Format) return false;
            return true;
        }

        // Han ideographs do not need word separators. Keep Latin/Greek units, identifiers
        // and combining characters intact even when embedded in a Chinese sentence.
        private static bool Whole(string text, int first, int end) =>
            (first == 0 || !WordPart(text[first]) || !WordPart(text[first - 1])) &&
            (end == text.Length || !WordPart(text[end - 1]) || !WordPart(text[end]));

        private static bool WordPart(char c)
        {
            if ((c >= '\u3400' && c <= '\u9fff') || (c >= '\uf900' && c <= '\ufaff')) return false;
            var type = char.GetUnicodeCategory(c);
            return char.IsLetterOrDigit(c) || type == UnicodeCategory.ConnectorPunctuation ||
                type == UnicodeCategory.NonSpacingMark || type == UnicodeCategory.SpacingCombiningMark;
        }
    }
}

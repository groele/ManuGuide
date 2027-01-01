using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.Scanners
{
    public sealed partial class JournalScanner
    {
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

        private static bool Safe(string value)
        {
            if (string.IsNullOrWhiteSpace(value) || value.Length > 512) return false;
            foreach (char c in value)
                if (char.IsControl(c) || char.IsSurrogate(c) || c == '\u2028' || c == '\u2029' ||
                    char.GetUnicodeCategory(c) == UnicodeCategory.Format) return false;
            return true;
        }

        private static bool WordPart(char c)
        {
            if ((c >= '\u3400' && c <= '\u9fff') || (c >= '\uf900' && c <= '\ufaff')) return false;
            var type = char.GetUnicodeCategory(c);
            return char.IsLetterOrDigit(c) || type == UnicodeCategory.ConnectorPunctuation ||
                type == UnicodeCategory.NonSpacingMark || type == UnicodeCategory.SpacingCombiningMark;
        }
    }
}

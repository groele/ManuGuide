using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // One trie per submission. Keep only rule labels, anonymous roles and locations.
    // Neither source text nor excerpts survive Inspect. Only the local UI sees the
    // preferred spelling from the profile, never the exported report.
    internal sealed class PackageTerminology
    {
        private const int MaxWork = 500000;
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\u2028', '\u2029' };
        private static readonly HashSet<string> References = new HashSet<string>(StringComparer.Ordinal)
        {
            "REFERENCES", "REFERENCE", "REFERENCE LIST", "BIBLIOGRAPHY", "WORKS CITED", "LITERATURE CITED",
            "REFERENCES CITED", "REFERENCES AND NOTES", "参考文献", "参考资料", "引用文献", "参考文献（REFERENCES）",
            "参考文献(REFERENCES)", "REFERENCES (参考文献)", "REFERENCES（参考文献）",
            "SUPPLEMENTARY REFERENCES", "SUPPLEMENTAL REFERENCES", "补充参考文献", "补充文献"
        };
        private static readonly HashSet<string> Legends = new HashSet<string>(StringComparer.Ordinal)
        {
            "FIGURE LEGENDS", "FIGURE CAPTIONS", "TABLE LEGENDS", "TABLE CAPTIONS", "FIGURES", "TABLES",
            "图注", "图表说明", "表注", "图题", "表题"
        };
        private static readonly Regex Caption = new Regex(
            @"\A\s*(?:(?:(?:supplementary|supplemental|supporting)\s+)?(?:fig(?:ure)?|table|tab)\.?|(?:补充|附|补)?[图表])\s*S?\s*[0-9]{1,4}\s*[.:：。|｜—–-]",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));

        private readonly Dictionary<string, List<Pattern>> patterns =
            new Dictionary<string, List<Pattern>>(StringComparer.OrdinalIgnoreCase);
        private readonly List<Entry> rules = new List<Entry>();
        private readonly MultiPatternTextMatcher matcher;
        private readonly List<FileEvidence> files = new List<FileEvidence>();
        private readonly List<string> skipped = new List<string>();
        private readonly List<string> overBudget = new List<string>();
        private int remaining = MaxWork;
        private readonly int styles;

        private sealed class Entry
        {
            internal string Label, LocalHint;
        }

        // The matcher trims and folds terms. Restore padding, verify the complete
        // literal and apply the same casing and boundary rules as JournalScanner.
        private sealed class Pattern
        {
            internal readonly int Rule;
            internal readonly bool Preferred;
            internal readonly string Needle;
            private readonly bool wholeWord;
            private readonly int leading;
            private readonly string alternative;
            private readonly List<int> offsets = new List<int>();
            private readonly StringComparison comparison, otherComparison;

            internal Pattern(int index, JournalRule rule, bool preferred)
            {
                Rule = index;
                Preferred = preferred;
                wholeWord = rule.WholeWord;
                Needle = preferred ? rule.Replacement : rule.Source;
                leading = Needle.Length - Needle.TrimStart().Length;
                alternative = preferred ? rule.Source : rule.Replacement;
                var source = rule.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
                var target = rule.Replacement.Length > rule.Source.Length
                    ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
                comparison = preferred ? target : source;
                otherComparison = preferred ? source : target;
                // For case-only rules the exact target wins. For expansions, e.g.
                // "film" -> "thin film", never flag the source inside the target.
                if (preferred && alternative.Length == Needle.Length) return;
                for (int i = 0; i <= alternative.Length - Needle.Length; ++i)
                    if (string.Compare(alternative, i, Needle, 0, Needle.Length,
                        StringComparison.OrdinalIgnoreCase) == 0) offsets.Add(i);
            }

            internal bool Matches(string text, int hit, int begin, int end, ref int work)
            {
                int start = hit - leading;
                if (--work < 0 || start < begin || Needle.Length > end - start ||
                    string.Compare(text, start, Needle, 0, Needle.Length, comparison) != 0 ||
                    (wholeWord && !Whole(text, start, start + Needle.Length))) return false;
                foreach (int offset in offsets)
                {
                    if (--work < 0) return false;
                    int other = start - offset;
                    if (other >= begin && alternative.Length <= end - other &&
                        (!wholeWord || Whole(text, other, other + alternative.Length)) &&
                        string.Compare(text, other, alternative, 0, alternative.Length, otherComparison) == 0) return false;
                }
                return true;
            }

            private static bool Whole(string text, int first, int end) =>
                (first == 0 || !WordPart(text[first]) || !WordPart(text[first - 1])) &&
                (end == text.Length || !WordPart(text[end - 1]) || !WordPart(text[end]));

            private static bool WordPart(char value)
            {
                if ((value >= '\u3400' && value <= '\u9fff') || (value >= '\uf900' && value <= '\ufaff')) return false;
                var type = char.GetUnicodeCategory(value);
                return char.IsLetterOrDigit(value) || type == UnicodeCategory.ConnectorPunctuation ||
                    type == UnicodeCategory.NonSpacingMark || type == UnicodeCategory.SpacingCombiningMark;
            }
        }

        private sealed class Occurrences
        {
            private readonly List<int> lines = new List<int>(3);
            private int count;
            private bool more;
            internal int PreferredLine;

            internal void Add(int line, bool preferred)
            {
                if (preferred)
                {
                    if (PreferredLine == 0) PreferredLine = line;
                    return;
                }
                ++count;
                if (lines.Count > 0 && lines[lines.Count - 1] == line) return;
                if (lines.Count < 3) lines.Add(line);
                else more = true;
            }

            internal void Describe(string name, List<string> flagged, List<string> preferred)
            {
                if (count > 0) flagged.Add($"{name} 共 {count} 处（第 {string.Join("、", lines)} 段{(more ? "等" : "")}）");
                if (PreferredLine > 0) preferred.Add($"{name} 第 {PreferredLine} 段");
            }
        }

        private sealed class FileEvidence
        {
            internal string Name;
            internal Occurrences[] Items;
        }

        internal PackageTerminology(JournalStandard journal, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var plan = JournalStandards.Effective(journal);
            int lastLine = 0, item = 0;
            for (int i = 0; i < plan.Rules.Count; ++i)
            {
                token.ThrowIfCancellationRequested();
                var rule = plan.Rules[i];
                if (rule.ScriptLine != lastLine) { lastLine = rule.ScriptLine; item = 0; }
                ++item;
                if (!rule.Enabled) continue;
                if (rule.Italic.HasValue)
                {
                    ++styles;
                    if (rule.Replacement.Length == 0 || (rule.Source == rule.Replacement && rule.MatchCase)) continue;
                }
                int index = rules.Count;
                rules.Add(new Entry
                {
                    Label = rule.ScriptLine == 0 ? $"手工 #{i + 1}" : $"脚本第 {lastLine} 行 · 第 {item} 项",
                    LocalHint = rule.Replacement.Length == 0 ? $"核对「{rule.Source}」" :
                        $"「{rule.Source}」→「{rule.Replacement}」"
                });
                Register(new Pattern(index, rule, false));
                if (rule.Replacement.Length != 0) Register(new Pattern(index, rule, true));
            }
            if (patterns.Count > 0) matcher = MultiPatternTextMatcher.Build(patterns.Keys, false, token);
        }

        private void Register(Pattern pattern)
        {
            string term = pattern.Needle.Trim();
            if (!patterns.TryGetValue(term, out var entries)) patterns.Add(term, entries = new List<Pattern>());
            entries.Add(pattern);
        }

        internal void Inspect(string text, string name, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (matcher == null) return;
            if (remaining < 0) { overBudget.Add(name); return; }
            var evidence = new FileEvidence { Name = name, Items = new Occurrences[rules.Count] };
            bool bibliography = false, scanned = false;
            int line = 0;
            try
            {
                for (int pos = 0; pos < text.Length;)
                {
                    token.ThrowIfCancellationRequested();
                    int start = pos;
                    int end = text.IndexOfAny(Breaks, pos);
                    if (end < 0) end = text.Length;
                    pos = end + 1;
                    if (pos < text.Length && text[end] == '\r' && text[pos] == '\n') ++pos;
                    ++line;
                    int first = start;
                    while (first < end && char.IsWhiteSpace(text[first])) ++first;
                    if (first == end) continue;
                    // Don't normalize every short prose line. Reference headings
                    // start with a few initials, a number, a prefix or a bracket.
                    char initial = char.ToUpperInvariant(text[first]);
                    if (end - first <= 96 && (bibliography || initial >= 128 || char.IsDigit(initial) ||
                        "RBWLSCPIXV[(".IndexOf(initial) >= 0))
                    {
                        string heading = SubmissionSections.HeadingKey(text.Substring(first, end - first));
                        if (References.Contains(heading)) { bibliography = true; continue; }
                        if (bibliography && (Legends.Contains(heading) || SubmissionSections.IsEnd(heading)))
                        { bibliography = false; continue; }
                    }
                    if (bibliography)
                    {
                        if (!Caption.IsMatch(text.Substring(first, Math.Min(end - first, 96)))) continue;
                        bibliography = false;
                    }
                    scanned = true;
                    foreach (var hit in matcher.FindInRange(text, start, end, token))
                    {
                        foreach (var entry in patterns[hit.Term])
                        {
                            token.ThrowIfCancellationRequested();
                            if (entry.Matches(text, hit.Start, start, end, ref remaining))
                            {
                                var locations = evidence.Items[entry.Rule] ??
                                    (evidence.Items[entry.Rule] = new Occurrences());
                                locations.Add(line, entry.Preferred);
                            }
                            if (remaining < 0) { overBudget.Add(name); return; }
                        }
                    }
                }
            }
            catch (RegexMatchTimeoutException) { skipped.Add(name); return; }
            token.ThrowIfCancellationRequested();
            if (scanned) files.Add(evidence);
            else skipped.Add(name);
        }

        internal void AppendTo(List<PackageFinding> rows, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (rules.Count == 0)
            {
                rows.Add(new PackageFinding("Unknown", "期刊用词",
                    "当前方案没有启用可核对的文字规则。仅涉及正斜体等字形的要求请在 Word 中检查。"));
                return;
            }
            if (skipped.Count > 0)
                rows.Add(new PackageFinding("Unknown", "期刊用词 · 核对范围受限",
                    string.Join("、", skipped) + " 未识别到可用正文或无法确认文献范围，请人工核对。"));
            if (overBudget.Count > 0)
                rows.Add(new PackageFinding("Unknown", "期刊用词 · 超过检查上限",
                    string.Join("、", overBudget) + " 未完成。候选比较超过 50 万次，请减少规则或分组核对。"));
            rows.Add(new PackageFinding("Info", "期刊用词 · 检查范围",
                $"在 {files.Count} 个已读文件中核对 {rules.Count} 条启用的文字规则。跳过可识别的文献列表。" +
                "按提取文本的换行计段，含空行。每份文件列出前 3 个命中段和推荐写法首次出现的位置。" +
                (styles > 0 ? $"另有 {styles} 条涉及字形，正斜体需在 Word 中复核。" : "")));
            for (int i = 0; i < rules.Count; ++i)
            {
                token.ThrowIfCancellationRequested();
                var flagged = new List<string>();
                var preferred = new List<string>();
                foreach (var file in files) file.Items[i]?.Describe(file.Name, flagged, preferred);
                if (flagged.Count == 0) continue;
                string detail = string.Join("。", flagged) + "。";
                if (preferred.Count > 0) detail += "推荐写法见 " + string.Join("、", preferred) + "。";
                rows.Add(new PackageFinding("Review", "期刊用词 · " + rules[i].Label, detail, rules[i].LocalHint));
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Both checks use the same boundaries and numbered, non-bibliography paragraphs.
    internal struct PackageParagraph
    {
        internal int Start, End, Number;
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

        internal static IEnumerable<PackageParagraph> Prose(string text, CancellationToken token)
        {
            bool bibliography = false;
            int line = 0;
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
                    // Only a single terminal stop may follow an otherwise exact heading.
                    // In particular, do not turn a dotted table of contents into a section.
                    if (heading.Length > 0 && ".。．".IndexOf(heading[heading.Length - 1]) >= 0)
                        heading = heading.Substring(0, heading.Length - 1).TrimEnd();
                    if (References.Contains(heading)) { bibliography = true; continue; }
                    if (bibliography && (Legends.Contains(heading) || SubmissionSections.IsEnd(heading)))
                    { bibliography = false; continue; }
                }
                if (bibliography)
                {
                    if (!Caption.IsMatch(text.Substring(first, Math.Min(end - first, 96)))) continue;
                    bibliography = false;
                }
                yield return new PackageParagraph { Start = start, End = end, Number = line };
            }
        }
    }

    // Accept only consecutive English initials in "long form (ABC)". The Word
    // scanner also handles loose first-use matches, unsuitable for comparing
    // definitions. Keep the short form local and never export manuscript words.
    internal sealed class PackageAcronyms
    {
        private const int MaxCandidates = 50000, MaxCodes = 4096, MaxRows = 50;
        private const int MaxExceptions = 65536, MaxSpan = 160;
        private static readonly char[] Opens = { '(', '（' };
        private static readonly Regex Roman = new Regex(@"\AX{0,3}(?:IX|IV|V?I{0,3})\z", RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));
        private static readonly HashSet<string> SkipWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            { "and", "the", "with", "for", "our", "from", "has", "was", "were", "are", "this", "that",
              "its", "but", "can", "may", "not", "see", "of", "in", "or", "as", "to", "is", "by", "we", "an", "on", "at", "it" };

        private sealed class Definition
        {
            internal string File;
            internal string Form;
            internal int Line;
            // A repeat in this file alone is never a cross-file conflict.
            internal string OtherForm;
            internal int OtherLine;
            internal bool Reported;
        }

        private readonly HashSet<string> exclusions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, Definition> first = new Dictionary<string, Definition>(StringComparer.Ordinal);
        private readonly List<PackageFinding> conflicts = new List<PackageFinding>();
        private int candidates, files, matched;
        private string incomplete;

        internal PackageAcronyms(string exceptions, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(exceptions)) return;
            if (exceptions.Length > MaxExceptions)
            {
                incomplete = "缩写例外超过 65,536 个字符，未检查缩写释义。请精简例外后重试。";
                return;
            }
            int start = 0;
            for (int pos = 0; pos <= exceptions.Length; pos++)
            {
                if ((pos & 255) == 0) token.ThrowIfCancellationRequested();
                if (pos < exceptions.Length && !char.IsWhiteSpace(exceptions[pos]) &&
                    ",，;；".IndexOf(exceptions[pos]) < 0) continue;
                int length = pos - start;
                if (length >= 3 && length <= 8) exclusions.Add(exceptions.Substring(start, length));
                start = pos + 1;
            }
        }

        internal void Inspect(string text, string name, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (incomplete != null) return;
            ++files;
            if (text.IndexOfAny(Opens) < 0) return;
            try
            {
                foreach (var line in PackageParagraph.Prose(text, token))
                {
                    for (int pos = line.Start; pos < line.End; ++pos)
                    {
                        pos = text.IndexOfAny(Opens, pos, line.End - pos);
                        if (pos < 0) break;
                        token.ThrowIfCancellationRequested();
                        int begin = SkipPadding(text, pos + 1, line.End);
                        int end = begin;
                        while (end < line.End && end - begin < 8 && text[end] >= 'A' && text[end] <= 'Z') ++end;
                        int close = SkipPadding(text, end, line.End);
                        if (end - begin < 3 || close >= line.End || text[close] != (text[pos] == '(' ? ')' : '）')) continue;
                        if (++candidates > MaxCandidates)
                        {
                            incomplete = "本组缩写候选超过 5 万处，请分组核对。";
                            return;
                        }
                        string code = text.Substring(begin, end - begin);
                        if (exclusions.Contains(code) || Roman.IsMatch(code)) continue;
                        if (first.TryGetValue(code, out var known) && known.Reported) continue;
                        string form = Expand(text, line.Start, pos, code);
                        if (form == null) continue;
                        if (known == null)
                        {
                            if (first.Count == MaxCodes)
                            {
                                incomplete = "本组不同缩写超过 4,096 种，请分组核对。";
                                return;
                            }
                            first.Add(code, new Definition { File = name, Line = line.Number, Form = form });
                        }
                        else Compare(code, known, form, name, line.Number);
                    }
                }
            }
            catch (RegexMatchTimeoutException)
            {
                incomplete = "文献范围识别超时，无法完整比对缩写释义。请分组核对。";
            }
        }

        private static int SkipPadding(string text, int start, int end)
        {
            int pos = start;
            while (pos < end && pos - start < 4 &&
                (text[pos] == '\t' || char.GetUnicodeCategory(text[pos]) == UnicodeCategory.SpaceSeparator)) ++pos;
            return pos;
        }

        private static bool Hyphen(char c) => c == '-' || c == '\u2010' || c == '\u2011' || c == '\u2013';
        private static bool StartsPhraseAfter(char c) => (c >= '\u3400' && c <= '\u9fff') ||
            (c >= '\uf900' && c <= '\ufaff') || ",:;(.!?\"“，：；（。".IndexOf(c) >= 0;
        private static bool Letter(char c) => c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z';

        private static string Expand(string text, int start, int open, string code)
        {
            int floor = Math.Max(start, open - MaxSpan);
            int at = open;
            var words = new string[code.Length];
            for (int i = code.Length - 1; i >= 0; --i)
            {
                while (at > floor && char.IsWhiteSpace(text[at - 1])) --at;
                if (i < code.Length - 1 && at > floor && Hyphen(text[at - 1])) --at;
                int end = at;
                while (at > floor && Letter(text[at - 1])) --at;
                if (end - at < 2 || end - at > 40 || char.ToUpperInvariant(text[at]) != code[i]) return null;
                if (at > start && !char.IsWhiteSpace(text[at - 1]))
                {
                    char before = text[at - 1];
                    if (i > 0 ? !Hyphen(before) : !StartsPhraseAfter(before)) return null;
                }
                string word = text.Substring(at, end - at);
                if (SkipWords.Contains(word)) return null;
                words[i] = word;
            }
            return string.Join(" ", words);
        }

        private static bool Same(string a, string b)
        {
            if (a.Length == b.Length) return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
            // A regular plural at the end is not enough to flag a new meaning.
            string longer = a.Length > b.Length ? a : b;
            string shorter = a.Length > b.Length ? b : a;
            return longer.Length == shorter.Length + 1 && longer.EndsWith("s", StringComparison.OrdinalIgnoreCase) &&
                longer.StartsWith(shorter, StringComparison.OrdinalIgnoreCase);
        }

        private void Compare(string code, Definition known, string form, string name, int line)
        {
            bool same = Same(known.Form, form);
            if (known.File == name)
            {
                if (!same && known.OtherForm == null) { known.OtherForm = form; known.OtherLine = line; }
                return;
            }
            if (same && (known.OtherForm == null || Same(known.OtherForm, form))) return;
            known.Reported = true;
            if (++matched > MaxRows) return;
            int origin = same ? known.OtherLine : known.Line;
            conflicts.Add(new PackageFinding("Review", $"跨文件缩写释义 · #{matched}",
                $"{known.File} 第 {origin} 段与{name} 第 {line} 段对同一缩写给出不同英文全称。请确认是否指同一概念。",
                $"缩写「{code}」"));
        }

        internal void AppendTo(List<PackageFinding> rows, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (incomplete != null)
            {
                rows.Add(new PackageFinding("Unknown", "跨文件缩写释义 · 核对范围受限", incomplete));
                return;
            }
            if (files < 2) return;
            rows.AddRange(conflicts);
            if (matched > MaxRows)
                rows.Add(new PackageFinding("Unknown", "跨文件缩写释义 · 未全部列出",
                    $"共 {matched} 种可能冲突，仅列出前 50 种。请分组核对其余缩写。"));
            rows.Add(new PackageFinding("Info", "跨文件缩写释义 · 检查范围",
                $"在 {files} 个可读文件中识别到 {first.Count} 种符合条件的缩写。仅比较英文全称后括号内 3–8 位大写字母，" +
                "全称各词首字母须依次对应。跳过回复信、可识别的文献列表和指定例外。每种缩写仅列一对位置，不推断缺失定义。"));
        }
    }

    // One trie per submission. Keep only rule labels, anonymous roles and locations.
    // Neither source text nor excerpts survive Inspect. Only the local UI sees the
    // preferred spelling from the profile, never the exported report.
    internal sealed class PackageTerminology
    {
        private const int MaxWork = 500000;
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
            internal int PlanIndex;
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
                    PlanIndex = i,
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
            bool scanned = false;
            try
            {
                foreach (var paragraph in PackageParagraph.Prose(text, token))
                {
                    int start = paragraph.Start, end = paragraph.End, line = paragraph.Number;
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

        internal void AppendTo(List<PackageFinding> rows, CancellationToken token) =>
            AppendWithReviewIndexes(rows, token, null);

        // Trial comparison needs the effective rule, never an ID regenerated on import,
        // the localized title, or the private hint. Keep both paths on the same scan.
        internal void AppendWithReviewIndexes(List<PackageFinding> rows, CancellationToken token,
            Action<int> onReview)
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
                onReview?.Invoke(rules[i].PlanIndex);
            }
        }
    }
}

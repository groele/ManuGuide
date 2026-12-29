using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal static class PackageReferences
    {
        // Numeric spaces are independent even when the same number occurs in all four.
        private const int Space = 10000, MaxRange = 100, MaxMentions = 50000;
        private static readonly string[] Labels = { "图 ", "表 ", "图 S", "表 S" };
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        private static Regex Rule(string pattern) => new Regex(pattern,
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromMilliseconds(200));
        private const string Label =
            @"(?:(?<![a-z0-9_])(?:(?<supp>(?:supplementary|supplemental|supporting)(?:\s+(?:information|materials?))?|suppl?\.?|si)\s+|" +
            @"(?<extended>extended\s+data)\s+)?(?:(?<table>tables?|tabs?)|figures?|figs?)\.?|" +
            @"(?:(?<supp>补充(?:材料|信息|资料)?|附|补)\s*)?(?:图|(?<table>表)))";
        private const string Number = @"(?<s>s\s*)?(?<n>[0-9]+)(?<panel>[a-z])?(?![a-z0-9_])";
        private static readonly Regex Marker = Rule(Label + @"\s*" + Number);
        private static readonly Regex RepeatLabel = Rule(@"\G" + Label + @"\s*" + Number);
        private static readonly Regex WordJoin = Rule(@"\G(?:(?<range>\bto\b)|\band\b|\bor\b)");
        // A number after a comma in a measurement is not a second figure.
        private static readonly Regex Measurement = Rule(
            @"\G\s*(?:(?:[-‐‑‒–—−~至±]|\bto\b)\s*[0-9]+(?:[.,][0-9]+)?\s*)?" +
            @"(?:[%°℃‰]|[μµunpckm]?(?:m|s|g|l|v|a|w|hz|ev|pa|mol|k|rad)(?![a-z0-9_])|" +
            @"(?:(?-i:[fpnumkMGμµ]?[TN]|[GT]Hz)|rpm|dB|ppm|ppb|images?|pixels?|frames?)(?![a-z0-9_])|" +
            @"(?:min|h|hrs?|days?|samples?|cells?)(?![a-z0-9_])|个|种|倍|次|年|毫米|纳米)");
        // An attached single-letter unit also looks like a panel ("6V", "7T").
        // Require an explicit experimental context before discarding that number.
        private static readonly Regex AttachedUnit = Rule(
            @"\G(?-i:[AVKTWNsmgh])(?:\s+(?:(?:was|were|is|are)\s+)?(?:applied|supplied|maintained|delivered)\b|" +
            @"\s*的(?:电压|电流|偏压|磁场|功率|温度|时间|质量))");
        private static readonly Regex Narrative = Rule(
            @"\G(?:shows?|illustrates?|reveals?|displays?|presents?|compares?|describes?|reports?|depicts?|lists?|summari[sz]es?|" +
            @"demonstrates?|exhibits?|gives?|provides?|indicates?|is|are|was|were|and|or|in|of|for|from|see|respectively)\b|" +
            @"\G(?:所示|显示|展示|列出|说明|给出|表明|可见|中的|和图|与图|及图)");
        private static readonly Regex Bibliography = Rule(
            @"^(?:(?:supplementary |supplemental )?references?(?: cited| and notes)?|bibliography|reference list|works cited|" +
            @"literature cited|参考文献|参考资料|引用文献|补充参考文献|补充文献|参考文献 ?\(references\)|references ?\(参考文献\))$");
        private static readonly Regex LegendHeading = Rule(
            @"^(?:figure (?:legends|captions)|figures|tables|table (?:legends|captions)|图注|图表说明|表注|图题|表题)$");
        private static readonly Regex Title = Rule(@"^(?:manuscript title|稿件标题|论文标题|title)\s*[:：]\s*(.+)$");

        internal sealed class Document
        {
            internal string Name;
            internal PackageRole Role;
            internal bool Ambiguous;
            internal string Title;
            internal readonly HashSet<int> Citations = new HashSet<int>();
            internal readonly Dictionary<int, int> Captions = new Dictionary<int, int>();
        }

        internal static Document Parse(string text, PackageRole role, string name, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var doc = new Document { Name = name, Role = role };
            // At most MaxRange keys are buffered. Reuse the buffer for every label in this document.
            var keys = new List<int>();
            bool bibliography = false, legends = role == PackageRole.Captions;
            int budget = MaxMentions, lines = 0;
            try
            {
                for (int pos = 0; pos < text.Length;)
                {
                    token.ThrowIfCancellationRequested();
                    int end = text.IndexOfAny(Breaks, pos);
                    if (end < 0) end = text.Length;
                    if (end - pos > 16384 || ++lines > 100000)
                        throw new InvalidDataException("段落过长或过多，未完成编号核对。");
                    string line = text.Substring(pos, end - pos).Trim();
                    pos = end + 1;
                    if (pos < text.Length && text[end] == '\r' && text[pos] == '\n') pos++;
                    if (line.Length == 0) continue;
                    if (lines <= 80 && line.Length <= 512 && doc.Title == null)
                    {
                        var title = Title.Match(line);
                        if (title.Success) doc.Title = string.Join(" ", title.Groups[1].Value.Split(
                            (char[])null, StringSplitOptions.RemoveEmptyEntries));
                    }
                    line = Narrow(line, out bool numbered);
                    if (line.Length <= 96 && (bibliography || char.IsDigit(line[0]) ||
                        "第[(一二三四五六七八九十百〇零IRBWLSCPXVFT参引补图表".IndexOf(char.ToUpperInvariant(line[0])) >= 0))
                    {
                        string heading = SubmissionSections.HeadingKey(line);
                        if (heading.EndsWith(".", StringComparison.Ordinal) || heading.EndsWith("。", StringComparison.Ordinal))
                            heading = heading.Substring(0, heading.Length - 1).TrimEnd();
                        if (Bibliography.IsMatch(heading)) { bibliography = true; continue; }
                        if (LegendHeading.IsMatch(heading)) { bibliography = false; legends = true; continue; }
                        if (bibliography && SubmissionSections.IsEnd(heading)) { bibliography = false; continue; }
                    }
                    if (!numbered) continue;
                    int after = 0;
                    for (var marker = Marker.Match(line); marker.Success; marker = Marker.Match(line, after))
                    {
                        token.ThrowIfCancellationRequested();
                        // Some journals put standalone captions after the last reference without a heading.
                        if (bibliography && marker.Index != 0) break;
                        after = marker.Index + marker.Length;
                        keys.Clear();
                        if (!Sequence(line, marker, role, keys, ref after, out bool panel))
                        {
                            doc.Ambiguous = true;
                            continue;
                        }
                        budget -= keys.Count;
                        if (budget < 0) throw new InvalidDataException("单个文件的图表编号过多，未能完整核对。");
                        int content = after;
                        while (content < line.Length && char.IsWhiteSpace(line[content])) content++;
                        bool separator = content < line.Length && ".:：。|｜—–-".IndexOf(line[content]) >= 0;
                        bool first = marker.Index == 0 && role != PackageRole.Response;
                        bool separatedTitle = first && content > after && content < line.Length &&
                            (legends || line[after] == '\t' || content - after > 1 ||
                            line.IndexOf('图', marker.Index, marker.Length) >= 0 ||
                            line.IndexOf('表', marker.Index, marker.Length) >= 0) &&
                            !Narrative.IsMatch(line, content) && char.IsLetterOrDigit(line[content]);
                        bool caption = first && (separator || separatedTitle);
                        if (bibliography && !caption) break;
                        if (first && (content == line.Length || separator && content + 1 == line.Length ||
                            caption && (keys.Count > 1 || panel)))
                        {
                            doc.Ambiguous = true;
                            continue;
                        }
                        if (caption)
                        {
                            int key = keys[0];
                            doc.Captions.TryGetValue(key, out int occurrences);
                            doc.Captions[key] = occurrences + 1;
                            // A mention in the legend cannot stand in for an in-body callout.
                            break;
                        }
                        else if (role != PackageRole.Captions)
                            foreach (int key in keys) doc.Citations.Add(key);
                    }
                }
            }
            catch (RegexMatchTimeoutException) { throw new InvalidDataException("编号表达式过于复杂，未能完整核对。"); }
            if (role == PackageRole.Captions && doc.Captions.Count == 0) doc.Ambiguous = true;
            return doc;
        }

        // Fold only full-width ASCII in the transient matching string, not the stored title.
        // Do not normalize other Unicode numbers or turn mathematical symbols into digits.
        private static string Narrow(string value, out bool numbered)
        {
            char[] copy = null;
            bool digit = false, label = false;
            int first = 0, second = 0;
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (c >= '\uff01' && c <= '\uff5e')
                {
                    if (copy == null) copy = value.ToCharArray();
                    copy[i] = c = (char)(c - 0xfee0);
                }
                // Every supported marker contains 图, 表, fig or tab. Avoid a full
                // regex search of paragraphs without digits or a candidate label.
                if (c >= '0' && c <= '9') digit = true;
                int ascii = c | 32;
                if (c == '图' || c == '表' || ascii == 'g' && second == 'i' && first == 'f' ||
                    ascii == 'b' && second == 'a' && first == 't') label = true;
                first = second;
                second = ascii;
            }
            numbered = label && digit;
            return copy == null ? value : new string(copy);
        }

        private static int NumberSpace(Match label, PackageRole role) =>
            (role == PackageRole.Supplement || label.Groups["supp"].Success || label.Groups["s"].Success ? 2 : 0) +
            (label.Groups["table"].Success ? 1 : 0);

        // Consume the complete list before deciding whether a line is a caption. Panels
        // refine an existing figure number, never create new figure numbers of their own.
        private static bool Sequence(string line, Match marker, PackageRole role, List<int> keys, ref int after, out bool panel)
        {
            panel = false;
            if (marker.Groups["extended"].Success || !TryNumber(line, marker, out int n) || Decimal(line, after)) return false;
            int space = NumberSpace(marker, role);
            keys.Add(space * Space + n);
            char previous = Letter(line, marker);
            if (previous == 0 && !ReadGroup(line, ref after, out previous)) return false;
            panel = previous != 0;
            bool ranged = false;
            int items = 1;
            while (ReadJoin(line, after, out int pos, out bool range))
            {
                int end = pos;
                bool supplement = end < line.Length && (line[end] == 's' || line[end] == 'S');
                if (supplement) end = SkipSpace(line, end + 1);
                int target = supplement ? space | 2 : space;
                int last;
                char suffix;
                if (end < line.Length && Digit(line[end]))
                {
                    last = ReadDigits(line, ref end);
                    suffix = ReadLetter(line, ref end);
                    // A word, e.g. "20mV", must not be shortened to a bare panel.
                    if (end < line.Length && Identifier(line[end])) return !range;
                    if (!range && !supplement && (Decimal(line, end) || Measurement.IsMatch(line, end) ||
                        suffix != 0 && AttachedUnit.IsMatch(line, end - 1))) break;
                    if (last == 0 || Decimal(line, end)) return false;
                }
                else
                {
                    var repeated = range ? RepeatLabel.Match(line, pos) : null;
                    if (repeated == null || !repeated.Success)
                    {
                        // Figs. 1a–c, 2(d), (e) and 3. Stop before ordinary prose.
                        if (previous == 0) return !range || EndsBeforeProse(line, pos);
                        char current = ReadLetter(line, ref pos);
                        if (current == 0 && !ReadGroup(line, ref pos, out current)) return false;
                        if (current == 0) return !range || EndsBeforeProse(line, pos);
                        if (++items > MaxRange || range && (ranged || current <= previous)) return false;
                        previous = current;
                        ranged = range;
                        after = pos;
                        continue;
                    }
                    end = repeated.Index + repeated.Length;
                    if (repeated.Groups["extended"].Success || !TryNumber(line, repeated, out last) ||
                        Decimal(line, end)) return false;
                    target = NumberSpace(repeated, role);
                    suffix = Letter(line, repeated);
                }
                if (++items > MaxRange) return false;
                if (suffix == 0 && !ReadGroup(line, ref end, out suffix)) return false;
                if (range)
                {
                    if (ranged || target != space || last < n || keys.Count + last - n > MaxRange) return false;
                    if (last == n && (previous == 0 || suffix <= previous)) return false;
                    for (int i = n + 1; i <= last; i++) keys.Add(space * Space + i);
                }
                else
                {
                    if (keys.Count >= MaxRange) return false;
                    keys.Add(target * Space + last);
                }
                panel |= suffix != 0;
                previous = suffix;
                ranged = range;
                n = last;
                space = target;
                after = end;
            }
            return true;
        }

        private static bool EndsBeforeProse(string line, int pos) =>
            pos < line.Length && ".。;,、:!?！？-‐‑‒–—−~至".IndexOf(line[pos]) < 0;

        private static int SkipSpace(string line, int pos)
        {
            while (pos < line.Length && char.IsWhiteSpace(line[pos])) pos++;
            return pos;
        }

        // Most separators are single characters. Only word connectors need regex
        // word-boundary rules. Advance the caller only after a complete item was read.
        private static bool ReadJoin(string line, int after, out int pos, out bool range)
        {
            pos = SkipSpace(line, after);
            range = false;
            if (pos >= line.Length) return false;
            switch (line[pos])
            {
                case '-': case '‐': case '‑': case '‒': case '–': case '—': case '−': case '~': case '至':
                    range = true;
                    break;
                case '和': case '及': case '与': case '&': break;
                case ',': case '、':
                    pos = SkipSpace(line, pos + 1);
                    // Oxford comma, as in "1(a), 2(b), and 3(c)".
                    if (pos < line.Length && "aAoO".IndexOf(line[pos]) >= 0)
                    {
                        var word = WordJoin.Match(line, pos);
                        int end = pos + word.Length;
                        if (word.Success && end < line.Length && char.IsWhiteSpace(line[end]))
                            pos = SkipSpace(line, end);
                    }
                    return true;
                case 'a': case 'A': case 'o': case 'O': case 't': case 'T':
                    var join = WordJoin.Match(line, pos);
                    if (!join.Success) return false;
                    range = join.Groups["range"].Success;
                    pos = SkipSpace(line, pos + join.Length);
                    return true;
                default: return false;
            }
            pos = SkipSpace(line, pos + 1);
            return true;
        }

        private static bool Digit(char c) => c >= '0' && c <= '9';
        private static bool AsciiLetter(char c) => (uint)((c | 32) - 'a') < 26;
        private static bool Identifier(char c) => c == '_' || Digit(c) || AsciiLetter(c);

        private static char ReadLetter(string line, ref int pos)
        {
            if (pos >= line.Length || !AsciiLetter(line[pos]) ||
                (pos + 1 < line.Length && Identifier(line[pos + 1]))) return '\0';
            return char.ToUpperInvariant(line[pos++]);
        }

        private static char Letter(string line, Match match)
        {
            var panel = match.Groups["panel"];
            return panel.Success ? char.ToUpperInvariant(line[panel.Index]) : '\0';
        }

        private static bool ReadGroup(string line, ref int after, out char last)
        {
            last = '\0';
            int open = SkipSpace(line, after);
            if (open >= line.Length || line[open] != '(') return true;
            int pos = SkipSpace(line, open + 1);
            last = ReadLetter(line, ref pos);
            if (last == 0) return true;
            bool ranged = false;
            for (int count = 1; count <= 26; count++)
            {
                pos = SkipSpace(line, pos);
                if (pos < line.Length && line[pos] == ')') { after = pos + 1; return true; }
                if (!ReadJoin(line, pos, out int next, out bool range))
                {
                    // An ordinary parenthetical, e.g. "Fig. 1 (a close-up)", is not a panel.
                    if (count == 1 && pos < line.Length && (char.IsLetter(line[pos]) ||
                        "=<>≤≥:".IndexOf(line[pos]) >= 0)) { last = '\0'; return true; }
                    return false;
                }
                char letter = ReadLetter(line, ref next);
                if (letter == 0 || range && (ranged || letter <= last)) return false;
                ranged = range;
                last = letter;
                pos = next;
            }
            return false;
        }

        // Zero is not a valid label. Consume overlong digit runs without integer overflow.
        private static int ReadDigits(string line, ref int pos)
        {
            int start = pos, value = 0;
            while (pos < line.Length && Digit(line[pos]))
            {
                if (pos - start < 4) value = value * 10 + line[pos] - '0';
                pos++;
            }
            return pos - start <= 4 ? value : 0;
        }

        private static bool TryNumber(string line, Match match, out int value)
        {
            int pos = match.Groups["n"].Index;
            value = ReadDigits(line, ref pos);
            return value > 0;
        }

        private static bool Decimal(string line, int index) =>
            index + 1 < line.Length && line[index] == '.' && char.IsDigit(line[index + 1]);

        internal static void Compare(List<Document> docs, bool compareAbsences, List<PackageFinding> rows, CancellationToken token)
        {
            var captions = new Dictionary<int, int>();
            var cited = new HashSet<int>();
            var main = docs.FirstOrDefault(d => d.Role == PackageRole.Main);
            foreach (var document in docs)
            {
                token.ThrowIfCancellationRequested();
                foreach (var item in document.Captions)
                {
                    captions.TryGetValue(item.Key, out int count);
                    captions[item.Key] = count + item.Value;
                }
                if (document.Role != PackageRole.Response) cited.UnionWith(document.Citations);
                if (!string.IsNullOrWhiteSpace(main?.Title) && !string.IsNullOrWhiteSpace(document.Title) && document != main &&
                    !string.Equals(main.Title, document.Title, StringComparison.OrdinalIgnoreCase))
                    rows.Add(new PackageFinding("Review", document.Name + " · 稿件标题与主稿不同",
                        "明确标注的标题与主稿不一致。请确认是否为补充材料专用标题或不同版本。"));
            }
            if (compareAbsences && captions.Count == 0 && cited.Count == 0)
            {
                rows.Add(new PackageFinding("Unknown", "图表编号", "未识别到主稿或补充材料中的数字图表编号。请核对格式或确认稿件不含图表。"));
                return;
            }
            foreach (var document in docs)
            {
                token.ThrowIfCancellationRequested();
                Report(rows, document.Name + " · 图表标题编号重复",
                    document.Captions.Keys.Where(k => captions[k] > 1), "请核对是否为重复编号、双语标题或分别提交的同一图注。");
                if (!compareAbsences) continue;
                Report(rows, document.Name + " · 引用未找到对应图表标题",
                    document.Citations.Where(k => !captions.ContainsKey(k)), "在所选文件中未找到对应标题。请核对独立图注、材料版本和编号格式。");
                Report(rows, document.Name + " · 图表标题未见正文引用",
                    document.Captions.Keys.Where(k => !cited.Contains(k)), "请核对主稿和补充材料中的引用。回复信中的提及不计入正文引用。");
            }
            if (!compareAbsences) return;
            var gaps = new List<int>();
            for (int space = 0; space < Labels.Length; space++)
            {
                int offset = space * Space;
                int last = captions.Keys.Where(k => k / Space == space).DefaultIfEmpty(offset).Max();
                for (int i = offset + 1; i < last; i++)
                {
                    if ((i & 255) == 0) token.ThrowIfCancellationRequested();
                    if (!captions.ContainsKey(i)) gaps.Add(i);
                }
            }
            Report(rows, "图表标题编号可能断档", gaps, "按主图、主表、补图、补表分别从 1 检查。分章编号或节选稿请人工确认。");
            rows.Add(new PackageFinding("Info", "图表编号对照",
                $"已对照 {captions.Count} 个不同的标题编号与 {cited.Count} 个不同的正文引用编号。仅识别常见数字编号及独立标题，不判断图像是否实际存在。"));
        }

        private static void Report(List<PackageFinding> rows, string title, IEnumerable<int> keys, string note)
        {
            int[] numbers = keys.OrderBy(k => k).ToArray();
            if (numbers.Length == 0) return;
            string display = string.Join("、", numbers.Take(12).Select(k => Labels[k / Space] + (k % Space)));
            if (numbers.Length > 12) display += $" 等 {numbers.Length} 个";
            rows.Add(new PackageFinding("Review", title, display + "。" + note));
        }
    }
}

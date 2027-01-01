using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal static partial class PackageReferences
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

        private static bool Digit(char c) => c >= '0' && c <= '9';

        private static bool Decimal(string line, int index) =>
            index + 1 < line.Length && line[index] == '.' && char.IsDigit(line[index + 1]);
    }
}

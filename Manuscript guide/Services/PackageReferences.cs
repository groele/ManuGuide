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
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\u2028', '\u2029' };
        private static Regex Rule(string pattern) => new Regex(pattern,
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(200));
        private static readonly Regex Marker = Rule(
            @"(?:(?<![a-z0-9_])(?:(?<supp>supplementary|supplemental|supp\.?|supporting|si)\s+)?" +
            @"(?:(?<table>tables?|tabs?\.?)|figures?|figs?\.?)|(?:(?<supp>补充|附|补)\s*)?(?:图|(?<table>表)))" +
            @"\s*(?<s>s\s*)?(?<n>[0-9]+)(?<panel>[a-z]|\([a-z]\))?(?![a-z0-9_])");
        private static readonly Regex More = Rule(
            @"\G\s*(?:(?<range>[-–—−~～至]|\bto\b)|(?:[,，、]\s*(?:(?:and|or)\s+)?|和|及|与|\band\b|\bor\b|&))" +
            @"\s*(?<s>s\s*)?(?<n>[0-9]+)(?<panel>[a-z]|\([a-z]\))?(?![a-z0-9_])");
        // A number after a comma in a measurement is not a second figure.
        private static readonly Regex Measurement = Rule(
            @"\G\s*(?:[%％°℃‰]|[μµunpckm]?(?:m|s|g|l|v|a|w|hz|ev|pa|mol|k|rad)\b|samples?\b|cells?\b|个|种|倍|次|年|毫米|纳米)");
        private static readonly Regex Narrative = Rule(
            @"\G(?:shows?|illustrates?|reveals?|displays?|presents?|compares?|describes?|reports?|depicts?|lists?|summari[sz]es?|" +
            @"demonstrates?|exhibits?|gives?|provides?|indicates?|is|are|was|were|and|or|in|of|for|from|see|respectively)\b|" +
            @"\G(?:所示|显示|展示|列出|说明|给出|表明|可见|中的|和图|与图|及图)");
        private static readonly Regex Bibliography = Rule(
            @"^(?:\d+[.、]?\s*)?(?:references|bibliography|reference list|works cited|参考文献|引用文献)[:：]?$");
        private static readonly Regex LegendHeading = Rule(
            @"^(?:figure (?:legends|captions)|figures|tables|table (?:legends|captions)|图注|图表说明|表注)[:：]?$");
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
            var doc = new Document { Name = name, Role = role };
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
                    if (line.Length <= 80)
                    {
                        if (Bibliography.IsMatch(line)) { bibliography = true; continue; }
                        if (LegendHeading.IsMatch(line)) { bibliography = false; legends = true; continue; }
                    }
                    for (var marker = Marker.Match(line); marker.Success; marker = marker.NextMatch())
                    {
                        token.ThrowIfCancellationRequested();
                        // Some journals put standalone captions after the last reference without a heading.
                        if (bibliography && marker.Index != 0) break;
                        int start = marker.Index + marker.Length;
                        if (!TryNumber(marker, out int n) || Decimal(line, start))
                        {
                            doc.Ambiguous = true;
                            continue;
                        }
                        bool supplement = marker.Groups["supp"].Success || marker.Groups["s"].Success ||
                            doc.Role == PackageRole.Supplement;
                        int space = (supplement ? 2 : 0) + (marker.Groups["table"].Success ? 1 : 0);
                        var keys = new List<int> { space * Space + n };
                        bool panel = marker.Groups["panel"].Success;
                        int after = start;
                        for (var next = More.Match(line, start); next.Success; next = More.Match(line, after))
                        {
                            if (!next.Groups["range"].Success && !next.Groups["s"].Success &&
                                (Measurement.IsMatch(line, next.Index + next.Length) ||
                                Decimal(line, next.Index + next.Length))) break;
                            if (keys.Count > MaxRange || !TryNumber(next, out int last) ||
                                next.Groups["s"].Success && !supplement || Decimal(line, next.Index + next.Length))
                            { doc.Ambiguous = true; break; }
                            if (next.Groups["range"].Success)
                            {
                                if (last <= n || last - n >= MaxRange)
                                { doc.Ambiguous = true; break; }
                                for (int i = n + 1; i < last; i++) keys.Add(space * Space + i);
                            }
                            panel |= next.Groups["panel"].Success;
                            keys.Add(space * Space + last);
                            n = last;
                            after = next.Index + next.Length;
                        }
                        budget -= keys.Count;
                        if (budget < 0) throw new InvalidDataException("单个文件的图表编号过多，未能完整核对。");
                        int content = after;
                        while (content < line.Length && char.IsWhiteSpace(line[content])) content++;
                        bool separator = content < line.Length && ".:：。|｜—–-".IndexOf(line[content]) >= 0;
                        bool first = marker.Index == 0 && role != PackageRole.Response;
                        bool separatedTitle = content > after && content < line.Length &&
                            (legends || line[after] == '\t' || content - after > 1 ||
                            marker.Value.IndexOf('图') >= 0 || marker.Value.IndexOf('表') >= 0) &&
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

        private static bool TryNumber(Match match, out int value)
        {
            value = 0;
            string number = match.Groups["n"].Value;
            return number.Length <= 4 && int.TryParse(number, out value) && value > 0 && value < Space;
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

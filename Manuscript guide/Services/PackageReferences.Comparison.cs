using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal static partial class PackageReferences
    {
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

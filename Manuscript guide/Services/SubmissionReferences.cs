using System;
using System.Collections.Generic;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Read only what the text actually exposes. Never infer a Word list number,
    // expand a field code or treat a paragraph offset as a reference number.
    internal static partial class SubmissionReferences
    {
        private const int MaxNumber = 9999, MaxGroup = 192, MaxRange = 500;

        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\u2028', '\u2029' };

        private static readonly char[] Openers = { '[', '［', '【' };

        private static readonly string[] Headings = {
            "references", "reference", "reference list", "bibliography", "works cited",
            "literature cited", "references cited", "references and notes", "参考文献", "参考资料", "引用文献",
            "参考文献（references）", "references (参考文献)"
        };

        private static readonly string[] Supplements = {
            "appendix", "appendices", "supplement", "supplementary material", "supplementary materials",
            "supplementary information", "supplemental material", "supplemental materials",
            "supplemental information", "supporting information", "supplementary references",
            "supplemental references", "supplementary appendix", "supplementary methods", "supplementary figures",
            "supplementary tables", "supplementary note", "supplementary notes",
            "supplementary information (si)", "supporting information (si)",
            "附录", "补充材料", "补充信息", "补充资料", "补充参考文献", "补充文献"
        };

        private static readonly string[] Endings = {
            "acknowledgments", "acknowledgements", "funding", "author contributions", "conflicts of interest",
            "competing interests", "data availability", "data availability statement", "figure legends",
            "figure captions", "tables", "figures", "notes", "致谢", "利益冲突", "作者贡献", "图注", "图表说明"
        };

        private static readonly string[] NonCitation = {
            "eq", "eqs", "equation", "equations", "fig", "figure", "table", "range", "interval", "ci",
            "array", "index", "arr", "axis", "direction", "图", "表", "公式", "方程", "区间", "晶向", "方向"
        };

        internal static List<SubmissionCheck> Inspect(string text) =>
            InspectCancellable(text, CancellationToken.None);

        internal static List<SubmissionCheck> InspectCancellable(string text, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var checks = InspectCore(text, token);
            token.ThrowIfCancellationRequested();
            return checks;
        }

        private static List<SubmissionCheck> InspectCore(string text, CancellationToken token)
        {
            if (string.IsNullOrEmpty(text)) return Unknown("没有可供比对的正文和文末条目。");
            int heading = -1, firstEntry = -1, end = text.Length;
            bool extraSection = false, bodyFields = false, any = false;
            var candidates = new List<BodyLine[]>();
            int candidateCount = 0, deferred = -1;
            for (int p = 0; p < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int start = p, stop = ScanLine(text, p, text.Length, token, out int mark, out int open, out bool field);
                if (heading < 0)
                {
                    if (field) bodyFields = true;
                    else if (open >= 0)
                    {
                        // Do not interpret a group until its bibliography is known.
                        // Segments avoid large allocations. Fall back to streaming
                        // the tail if a manuscript has >32K candidate paragraphs.
                        if (candidateCount < MaxCandidates)
                        {
                            int slot = candidateCount % Block;
                            if (slot == 0) candidates.Add(new BodyLine[Block]);
                            candidates[candidateCount / Block][slot] = new BodyLine(p, stop, open);
                            ++candidateCount;
                        }
                        else if (deferred < 0) deferred = p;
                    }
                }
                int lineStart = start;
                p = stop + 1;
                Trim(text, ref start, ref stop, token);
                if (start >= stop)
                {
                    // A Word cell delimiter is spacing here, but not ordinary whitespace.
                    if (!any && text.IndexOf('\a', lineStart, start - lineStart) >= 0) any = true;
                    continue;
                }
                // Never infer a section or read an apparent entry from inside
                // a field spanning paragraphs, including an unclosed field.
                any = true;
                if (mark >= 0)
                {
                    int depth = 0;
                    for (int i = mark; i < stop; ++i)
                    {
                        if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                        if (text[i] == '\u0013') ++depth;
                        if (text[i] == '\u0015' && --depth < 0) break;
                    }
                    if (depth != 0) return Unknown("存在跨段或不完整的域码，请先显示域结果后人工复核。");
                    continue;
                }
                if (stop - start > 96) continue;
                // Most body lines never need a substring or any heading comparison.
                int first = start;
                while (first < stop && Digit(text[first])) ++first;
                if (first != start)
                {
                    if (first < stop && ".．、)）".IndexOf(text[first]) >= 0) ++first;
                    while (first < stop && Space(text[first])) ++first;
                }
                if (first == stop) continue;
                // Endings only apply after the bibliography. Avoid allocating a title
                // and testing every heading for ordinary prose in the main body.
                char initial = text[first];
                bool numbered = heading >= 0 && first != start;
                bool possibleHeading = !numbered && "rRbBwWlL参引".IndexOf(initial) >= 0;
                bool possibleSupplement = "aAsS附补".IndexOf(initial) >= 0;
                bool possibleEnding = heading >= 0 && !numbered && "aAfFcCdDtTnN致利作图".IndexOf(initial) >= 0;
                if (!possibleHeading && !possibleSupplement && !possibleEnding) continue;
                while (stop > first && (text[stop - 1] == ':' || text[stop - 1] == '：')) --stop;
                while (stop > first && char.IsWhiteSpace(text[stop - 1])) --stop;
                string title = text.Substring(first, stop - first);
                if (possibleHeading && Is(title, Headings, false))
                {
                    if (heading >= 0) return Unknown("存在多个参考文献标题，无法区分目录、分章文献与主文献表。");
                    heading = start;
                    firstEntry = p;
                }
                else if ((possibleSupplement && Is(title, Supplements, true)) || (possibleEnding && Is(title, Endings, false)))
                {
                    extraSection = true;
                    end = start;
                    break;
                }
            }
            if (!any) return Unknown("没有可供比对的正文和文末条目。");
            if (heading < 0)
                return Unknown(extraSection ? "附录或补充材料之前未找到独立的参考文献标题，未混用后续条目。" :
                    "未找到独立的 References、Bibliography 或“参考文献”等标题，无法确定文末范围。");

            int[] rows = new int[MaxNumber + 1];
            // DOI recognition needs up to eight code units to identify a prefix.
            // Keep the seven-unit overlap when probing the next chunk.
            SubmissionDoi doi = null;
            for (int cursor = firstEntry; cursor < end;)
            {
                token.ThrowIfCancellationRequested();
                int next = cursor + Math.Min(16384, end - cursor);
                doi = SubmissionDoi.Create(text, cursor, next + Math.Min(7, end - next));
                if (doi != null) break;
                cursor = next;
            }
            int count = 0, firstNumber = 0, max = 0, previous = 0, duplicateAt = -1, reverseAt = -1;
            bool mixed = false, fields = false;
            for (int p = firstEntry; p < end;)
            {
                token.ThrowIfCancellationRequested();
                int start = p, stop = ScanLine(text, p, end, token, out _, out _, out bool mayHaveField);
                p = stop + 1;
                Trim(text, ref start, ref stop, token);
                if (start >= stop) continue;
                if (mayHaveField && Field(text, start, stop, token)) { fields = mixed = true; doi?.SkipField(); continue; }
                int number = Entry(text, start, stop, token);
                // An isolated "(2024) Author" or "2024. Title" is more likely
                // a date than an entry in an otherwise short bibliography.
                if (Year(number) && max < 1799) number = 0;
                bool doiContinuation = doi?.Read(text, start, stop, number) == true;
                if (number == 0) { if (!doiContinuation) mixed = true; continue; }
                if (count++ == 0) firstNumber = number;
                if (rows[number] == 0) rows[number] = start + 1;
                else
                {
                    if (duplicateAt < 0) duplicateAt = start;
                    rows[number] = -Math.Abs(rows[number]);
                }
                if (number < previous && reverseAt < 0) reverseAt = start;
                previous = number;
                max = Math.Max(max, number);
            }
            var doiResult = doi?.Result(text, (source, at) => Target(source, at, token));
            if (count == 0)
            {
                var manual = Unknown(fields ? "文末包含域码，无法可靠读取条目编号。请在文献管理器中复核。" :
                    "文末未识别到显式编号条目。仅核验 [1]、1.、(1) 等文本编号，不推断自动编号、上标或作者年份。");
                if (doiResult != null) manual.Add(doiResult);
                return manual;
            }

            var checks = new List<SubmissionCheck>(8);
            var duplicates = new Numbers();
            var gaps = new Numbers();
            int distinct = 0, gapAt = -1;
            // A prefix count lets us locate the first incomplete citation range
            // without expanding it or revisiting the body after the join.
            int[] present = new int[max + 1];
            for (int n = 1; n <= max; n++)
            {
                if (rows[n] != 0)
                {
                    ++distinct;
                    int at = Math.Abs(rows[n]) - 1;
                    if (gaps.Count != 0 && (gapAt < 0 || at < gapAt)) gapAt = at;
                }
                else if (distinct > 0) gaps.Add(n);
                present[n] = distinct;
                if (rows[n] < 0) duplicates.Add(n);
            }
            checks.Add(new SubmissionCheck(SubmissionLevel.Info, "文末编号",
                $"识别 {count} 条显式编号文献，含 {distinct} 个不同编号。"
                + (extraSection ? "已止于后续独立章节。" : ""), ruleId: "numbered.entries"));
            if (duplicates.Count != 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Attention, "文献编号重复",
                    $"重复编号 {duplicates}，请核对条目。", Target(text, duplicateAt, token), ruleId: "numbered.duplicate"));
            if (!mixed && (gaps.Count != 0 || firstNumber != 1 || reverseAt >= 0))
                checks.Add(new SubmissionCheck(SubmissionLevel.Review, "文献编号连续性",
                    (firstNumber == 1 ? "" : $"首条编号为 {firstNumber}。") +
                    (gaps.Count == 0 ? "" : $"缺号 {gaps}。") +
                    (reverseAt < 0 ? "" : "存在倒序，请核对条目次序。"),
                    Target(text, gapAt >= 0 ? gapAt : reverseAt >= 0 ? reverseAt : Math.Abs(rows[firstNumber]) - 1, token), ruleId: "numbered.order"));

            fields |= bodyFields;
            var cites = new Citations();
            for (int i = 0; i < candidateCount; ++i)
            {
                if ((i & 255) == 0) token.ThrowIfCancellationRequested();
                var line = candidates[i / Block][i % Block];
                cites.Read(text, line.Start, line.End, line.Open, present, token);
            }
            for (int p = deferred; p >= 0 && p < heading;)
            {
                token.ThrowIfCancellationRequested();
                int stop = ScanLine(text, p, heading, token, out _, out int open, out bool field);
                if (!field && open >= 0) cites.Read(text, p, stop, open, present, token);
                p = stop + 1;
            }
            var missing = new Numbers();
            var unused = new Numbers();
            int active = 0, cited = 0, overlap = 0, unusedAt = -1;
            for (int n = 1; n <= Math.Max(max, cites.Max); ++n)
            {
                active += cites.Delta[n];
                if (active > 0)
                {
                    ++cited;
                    if (rows[n] == 0) missing.Add(n);
                    else ++overlap;
                }
                else if (rows[n] != 0)
                {
                    unused.Add(n);
                    if (unusedAt < 0) unusedAt = Math.Abs(rows[n]) - 1;
                }
            }
            if (cited != 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Info, "正文方括号引用",
                    $"识别 {cites.Groups} 组、{cited} 个不同编号，其中 {overlap} 个可与文末对应。", ruleId: "numbered.citations"));
            if (!mixed && missing.Count > 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Review, "正文引用未找到条目",
                    $"文末显式编号中未见 {missing}，请核对是否为文献引用。",
                    CitationTarget(text, cites.MissingAt, cites.MissingEnd, token), ruleId: "numbered.missing"));
            if (!mixed && !fields && !cites.Uncertain && overlap > 0 && unused.Count > 0)
                checks.Add(new SubmissionCheck(SubmissionLevel.Review, "文末条目未见正文方括号引用",
                    $"涉及编号 {unused}。若使用上标或其他引文格式，请人工确认。", Target(text, unusedAt, token), ruleId: "numbered.uncited"));

            string limitations = (mixed ? "文末有未识别行或混合格式，未推断缺号及缺引。" : "") +
                (fields ? "已跳过含域码的段落。" : "") +
                (cites.Uncertain ? "有范围或语境不明的方括号，未推断未引条目。" : "") +
                (cited == 0 ? "未识别到正文方括号引用。" : overlap == 0 ? "正文和文末无共同编号。" : "");
            checks.Add(new SubmissionCheck(limitations.Length == 0 ? SubmissionLevel.Info : SubmissionLevel.Unknown,
                "文献核验范围", limitations + "仅比对可见编号，不推断自动编号、上标或作者年份，不核验文献内容。", ruleId: "numbered.scope"));
            if (doiResult != null) checks.Add(doiResult);
            return checks;
        }

        private static List<SubmissionCheck> Unknown(string detail) => new List<SubmissionCheck>
        {
            new SubmissionCheck(SubmissionLevel.Unknown, "参考文献待人工核验", detail, ruleId: "numbered.scope")
        };

        private static char Closing(char c) => c == '[' ? ']' : c == '［' ? '］' :
            c == '【' ? '】' : c == '(' ? ')' : c == '（' ? '）' : '\0';

        private static bool Dash(char c) => c == '-' || c == '–' || c == '—' || c == '−';

        private static bool Digit(char c) => c >= '0' && c <= '9';

        private static bool Year(int n) => n >= 1800 && n <= 2199;

        private static bool Space(char c) => char.IsWhiteSpace(c) || c == '\a';

        private static void Skip(string s, ref int p, int end, CancellationToken token = default)
        {
            while (p < end && Space(s[p]))
                if ((++p & 4095) == 0) token.ThrowIfCancellationRequested();
        }

        private static void Trim(string s, ref int p, ref int end, CancellationToken token = default)
        {
            Skip(s, ref p, end, token);
            while (p < end && Space(s[end - 1]))
                if ((--end & 4095) == 0) token.ThrowIfCancellationRequested();
        }

        private const int Block = 512, MaxCandidates = 32768;

        private static bool HasToken(string s, int p, int end, string token) => end - p >= token.Length &&
            string.Compare(s, p, token, 0, token.Length, StringComparison.OrdinalIgnoreCase) == 0;

        private static bool Inline(char c) =>
            !char.IsControl(c) && !char.IsSurrogate(c) && c != '\u2028' && c != '\u2029';
    }
}

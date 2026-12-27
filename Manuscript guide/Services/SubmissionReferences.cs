using System;
using System.Collections.Generic;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Read only what the text actually exposes. Never infer a Word list number,
    // expand a field code or treat a paragraph offset as a reference number.
    internal static class SubmissionReferences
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

        private sealed class Numbers
        {
            private readonly StringBuilder sample = new StringBuilder();
            internal int Count;
            internal void Add(int n)
            {
                if (++Count <= 6) { if (Count > 1) sample.Append("、"); sample.Append(n); }
            }
            public override string ToString() => Count <= 6 ? sample.ToString() : sample + $" 等 {Count} 个";
        }

        // Difference array: even a dense manuscript with many repeated ranges
        // requires just two increments per range. A malformed group commits nothing.
        private sealed class Citations
        {
            internal readonly int[] Delta = new int[MaxNumber + 2];
            private readonly int[] pairs = new int[MaxGroup];
            internal int Groups, Max;
            internal int MissingAt = -1, MissingEnd;
            internal bool Uncertain;

            internal void Read(string s, int start, int end, int first, int[] present, CancellationToken token)
            {
                int last = present.Length - 1;
                for (int p = first; p < end;)
                {
                    token.ThrowIfCancellationRequested();
                    int width = Math.Min(4096, end - p);
                    int at = p == first ? first : s.IndexOfAny(Openers, p, width);
                    if (at < 0) { p += width; continue; }
                    // Skip runs of markup without repeating an IndexOfAny search per bracket.
                    int outer = at;
                    while (at + 1 < end && s[at + 1] == s[at])
                    {
                        if ((++at & 4095) == 0) token.ThrowIfCancellationRequested();
                    }
                    p = at + 1;
                    int limit = p + Math.Min(end - p, MaxGroup);
                    Skip(s, ref p, limit);
                    if (p == limit || !Digit(s[p])) continue;
                    char close = Closing(s[at]);
                    int count = 0;
                    bool complete = false;
                    while (p < limit && count + 2 <= pairs.Length)
                    {
                        int lo = Number(s, ref p, limit);
                        if (lo == 0) break;
                        Skip(s, ref p, limit);
                        int hi = lo;
                        if (p < limit && Dash(s[p]))
                        {
                            ++p;
                            Skip(s, ref p, limit);
                            hi = Number(s, ref p, limit);
                            if (hi <= lo || hi - lo >= MaxRange) break;
                            Skip(s, ref p, limit);
                        }
                        if (p >= limit || (hi > last && (Year(hi) || hi > last + 100))) break;
                        pairs[count++] = lo;
                        pairs[count++] = hi;
                        if (s[p] == close) { ++p; complete = true; break; }
                        if (",，、;；".IndexOf(s[p]) < 0) break;
                        ++p;
                        Skip(s, ref p, limit);
                    }
                    if (!complete || outer != at || Ambiguous(s, at, p, start, end, token))
                    {
                        Uncertain = true;
                        continue;
                    }
                    ++Groups;
                    for (int i = 0; i < count; i += 2)
                    {
                        int lo = pairs[i], hi = pairs[i + 1];
                        if (MissingAt < 0 && (hi > last || present[hi] - present[lo - 1] != hi - lo + 1))
                        {
                            MissingAt = at;
                            MissingEnd = p;
                        }
                        ++Delta[lo];
                        --Delta[hi + 1];
                        Max = Math.Max(Max, hi);
                    }
                }
            }
        }

        private static bool Ambiguous(string s, int at, int after, int start, int end, CancellationToken token)
        {
            int left = at - 1;
            while (left >= start && Space(s[left]))
                if ((--left & 4095) == 0) token.ThrowIfCancellationRequested();
            Skip(s, ref after, end, token);
            if (left >= start && (Dash(s[left]) || "=+*/<>≤≥".IndexOf(s[left]) >= 0)) return true;
            if (after < end && (Dash(s[after]) || "=+*/<>≤≥".IndexOf(s[after]) >= 0)) return true;
            if (left >= start && s[left] == '.') --left;
            if (left < start) return false;
            char last = s[left];
            if (last >= 'A' && last <= 'Z') last = (char)(last + ('a' - 'A'));
            foreach (string prefix in NonCitation)
            {
                if (last < 128 && prefix[prefix.Length - 1] != last) continue;
                int pos = left + 1 - prefix.Length;
                if (pos < start || (prefix[0] < 128 && pos > start && char.IsLetter(s[pos - 1]))) continue;
                if (string.Compare(s, pos, prefix, 0, prefix.Length, StringComparison.OrdinalIgnoreCase) == 0) return true;
            }
            return left == at - 1 && left >= start && s[left] < 128 && char.IsLetter(s[left]) &&
                (left == start || !char.IsLetter(s[left - 1]));
        }

        private static int Entry(string s, int p, int end, CancellationToken token)
        {
            char close = Closing(s[p]);
            if (close != '\0') { ++p; Skip(s, ref p, end, token); }
            int value = Number(s, ref p, end);
            if (value == 0) return 0;
            if (close != '\0') Skip(s, ref p, end, token);
            if (p == end || (close != '\0' ? s[p] != close : ".．)）".IndexOf(s[p]) < 0)) return 0;
            if (close == '\0' && p + 1 < end && Digit(s[p + 1])) return 0;
            ++p;
            Skip(s, ref p, end, token);
            return p < end ? value : 0;
        }

        private static int Number(string s, ref int p, int end)
        {
            if (p == end || s[p] == '0') return 0;
            int n = 0;
            while (p < end && Digit(s[p]))
            {
                n = n * 10 + s[p++] - '0';
                if (n > MaxNumber) return 0;
            }
            return n;
        }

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
        private readonly struct BodyLine
        {
            internal readonly int Start, End, Open;
            internal BodyLine(int start, int end, int open) { Start = start; End = end; Open = open; }
        }

        // Collect line boundaries, field hints and the first possible citation
        // together. A field AFTER a bracket still disqualifies the whole line.
        private static int ScanLine(string s, int start, int end, CancellationToken token,
            out int mark, out int open, out bool field)
        {
            mark = open = -1;
            bool hint = false;
            int p = start;
            while (p < end)
            {
                int stop = p + Math.Min(4096, end - p);
                for (; p < stop; ++p)
                {
                    char c = s[p];
                    if (c < 32)
                    {
                        if (c >= '\n' && c <= '\r') goto Finished;
                        if (c >= '\u0013' && c <= '\u0015' && mark < 0) mark = p;
                    }
                    else if (c == '[' || c == '［' || c == '【') { if (open < 0) open = p; }
                    else if (c == '\u2028' || c == '\u2029') goto Finished;
                    else if (c == '_' || ((c == 'D' || c == 'd') && p > start && (s[p - 1] == 'D' || s[p - 1] == 'd'))) hint = true;
                }
                if (p < end) token.ThrowIfCancellationRequested();
            }
        Finished:
            field = mark >= 0 || (hint && Field(s, start, p, token));
            return p;
        }
        private static int LineEnd(string s, int p, int end)
        {
            int i = s.IndexOfAny(Breaks, p, end - p);
            return i < 0 ? end : i;
        }
        private static bool Field(string s, int p, int end, CancellationToken token)
        {
            // One pass over this paragraph. Check each ADDIN token independently:
            // "paddingADDIN ..." must not mask a valid tag later in the same line.
            for (int i = p; i < end; ++i)
            {
                if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                char c = s[i];
                if (c >= '\u0013' && c <= '\u0015') return true;
                if (c == '_')
                {
                    if (i - p >= 3 && (HasToken(s, i - 3, end, "CSL_CITATION") ||
                        HasToken(s, i - 3, end, "CSL_BIBLIOGRAPHY"))) return true;
                }
                else if ((c == 'D' || c == 'd') && i > p && end - i >= 5 &&
                    (s[i + 1] == 'D' || s[i + 1] == 'd') && HasToken(s, i - 1, end, "ADDIN ") &&
                    (i == p + 1 || !char.IsLetterOrDigit(s[i - 2]))) return true;
            }
            return false;
        }
        private static bool HasToken(string s, int p, int end, string token) => end - p >= token.Length &&
            string.Compare(s, p, token, 0, token.Length, StringComparison.OrdinalIgnoreCase) == 0;

        private static bool Is(string s, string[] choices, bool prefix)
        {
            foreach (string value in choices)
            {
                if (s.Equals(value, StringComparison.OrdinalIgnoreCase)) return true;
                if (!prefix || s.Length <= value.Length || !s.StartsWith(value, StringComparison.OrdinalIgnoreCase)) continue;
                int i = value.Length;
                if (s[i] == ':' || s[i] == '：') return true;
                if (!Space(s[i]) && value != "附录") continue;
                Skip(s, ref i, s.Length);
                int label = i;
                while (i < s.Length && (Digit(s[i]) || (s[i] >= 'A' && s[i] <= 'Z') ||
                    (value == "附录" && "一二三四五六七八九十".IndexOf(s[i]) >= 0))) ++i;
                if (i == label || i - label > 3) continue;
                Skip(s, ref i, s.Length);
                if (i == s.Length || ".:：、-–—".IndexOf(s[i]) >= 0) return true;
            }
            return false;
        }

        private static string CitationTarget(string s, int at, int end, CancellationToken token)
        {
            if (at < 0 || end <= at || end - at > 100) return null;
            for (int i = at; i < end; ++i)
                if (char.IsControl(s[i]) || char.IsSurrogate(s[i])) return null;
            string exact = Unique(s, at, end, token);
            if (exact != null) return exact;
            int pad = Math.Min(16, (100 - (end - at)) / 2);
            int left = at, right = end;
            while (left > 0 && at - left < pad && Inline(s[left - 1])) --left;
            while (right < s.Length && right - end < pad && Inline(s[right])) ++right;
            Trim(s, ref left, ref right);
            return Unique(s, left, right, token);
        }

        private static bool Inline(char c) =>
            !char.IsControl(c) && !char.IsSurrogate(c) && c != '\u2028' && c != '\u2029';

        private static string Target(string s, int at, CancellationToken token)
        {
            if (at < 0) return null;
            int end = LineEnd(s, at, at + Math.Min(80, s.Length - at));
            // Word often inserts a tab after the entry number. Use a unique
            // fragment of the title rather than passing controls to Word Find.
            int tab = s.IndexOf('\t', at, end - at);
            if (tab >= 0 && tab - at < 12) { at = tab + 1; Skip(s, ref at, end); }
            int stop = at;
            while (stop < end && Inline(s[stop])) ++stop;
            return stop - at >= 4 ? Unique(s, at, stop, token) : null;
        }

        private static string Unique(string s, int at, int end, CancellationToken token)
        {
            string fragment = s.Substring(at, end - at).TrimEnd();
            if (fragment.Length == 0) return null;
            // The candidate itself is the known match at "at". Inspect every
            // other possible start, including overlaps crossing chunk edges.
            int last = s.Length - fragment.Length;
            for (int p = 0; p <= last;)
            {
                token.ThrowIfCancellationRequested();
                if (p == at) { ++p; continue; }
                int count = Math.Min(16384, (p < at ? at : last + 1) - p);
                if (s.IndexOf(fragment, p, count + fragment.Length - 1, StringComparison.Ordinal) >= 0)
                    return null;
                p += count;
            }
            return fragment;
        }
    }
}

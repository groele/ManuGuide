using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Operates on visible main-story text only. It checks headings and nearby
    // text, never scientific completeness or the content of a figure.
    internal static class SubmissionSections
    {
        private const int TextLimit = 2000000, ParagraphLimit = 50000;
        private const int HeadingLimit = 256, LongParagraph = 16384;
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        private static readonly Regex Number = Pattern(
            @"\A(?:(?:CHAPTER|SECTION|PART) +(?:[0-9]{1,4}|[IVX]{1,7})(?:[.．:：、\-—] *| +)" +
            @"|第\s*[0-9０-９一二三四五六七八九十百〇零两]{1,6}\s*[章节篇部]\s*[、.．:：]?\s*" +
            @"|[（(]\s*[0-9０-９一二三四五六七八九十百〇零IVX]{1,6}\s*[)）]\s*" +
            @"|(?:[0-9０-９]{1,4}(?:[.．][0-9０-９]{1,3}){0,5}|[IVX]{1,7}|[一二三四五六七八九十百〇零]{1,6})" +
            @"(?:[.．。、:：)）]\s*|\s+|(?=[\u3400-\u9fff])))");
        private static readonly Regex Appendix = Pattern(
            @"\A(?:(?:APPENDIX|APPENDICES|SUPPLEMENT) |附录 ?)(?:[A-Z]|[0-9０-９一二三四五六七八九十]{1,3}|[IVX]{1,6})" +
            @"(?:[.．:：、\-—] ?\S.*)?\z");
        private static Regex Pattern(string pattern) => new Regex(pattern,
            RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromMilliseconds(100));

        private static readonly HashSet<string> Ends = new HashSet<string>(StringComparer.Ordinal)
        {
            "REFERENCES", "REFERENCE", "REFERENCE LIST", "BIBLIOGRAPHY", "WORKS CITED", "LITERATURE CITED",
            "REFERENCES CITED", "REFERENCES AND NOTES", "参考文献", "参考资料", "引用文献", "参考文献（REFERENCES）",
            "REFERENCES (参考文献)", "APPENDIX", "APPENDICES", "SUPPLEMENT", "SUPPLEMENTARY INFORMATION",
            "SUPPLEMENTAL INFORMATION", "SUPPORTING INFORMATION", "SUPPLEMENTARY MATERIALS", "SUPPLEMENTARY MATERIAL",
            "SUPPLEMENTAL MATERIALS", "SUPPLEMENTAL MATERIAL", "SUPPLEMENTARY METHODS", "SUPPLEMENTARY FIGURES",
            "SUPPLEMENTARY TABLES", "SUPPLEMENTARY REFERENCES", "SUPPLEMENTARY APPENDIX", "SUPPLEMENTARY NOTES",
            "SUPPLEMENTARY NOTE", "SUPPORTING INFORMATION (SI)", "SUPPLEMENTARY INFORMATION (SI)",
            "附录", "补充材料", "补充信息", "补充资料", "补充参考文献", "补充文献"
        };

        // A common unconfigured heading is not evidence that the previous section has body text.
        private static readonly HashSet<string> OtherHeadings = new HashSet<string>(StringComparer.Ordinal)
        {
            "ABSTRACT", "KEYWORDS", "INTRODUCTION", "BACKGROUND", "METHODS", "MATERIALS AND METHODS",
            "MATERIALS & METHODS", "METHODOLOGY", "EXPERIMENTAL", "RESULTS", "DISCUSSION", "RESULTS AND DISCUSSION",
            "CONCLUSION", "CONCLUSIONS", "ACKNOWLEDGMENTS", "ACKNOWLEDGEMENTS", "FUNDING", "DATA AVAILABILITY",
            "AUTHOR CONTRIBUTIONS", "COMPETING INTERESTS", "CONFLICT OF INTEREST", "CONFLICTS OF INTEREST",
            "摘要", "关键词", "引言", "绪论", "前言", "背景", "方法", "材料与方法", "结果", "讨论", "结果与讨论",
            "结论", "致谢", "资助信息", "数据可用性", "作者贡献", "利益冲突"
        };

        // Rule out non-heading prose before folding case and allocating a string.
        // Keep every non-ASCII initial on the full recognition path.
        private static readonly bool[] FixedInitials = Initials();

        private static bool[] Initials()
        {
            var allowed = new bool[128];
            foreach (var heading in Ends) if (heading[0] < 128) allowed[heading[0]] = true;
            foreach (var heading in OtherHeadings) if (heading[0] < 128) allowed[heading[0]] = true;
            foreach (char initial in "0123456789([IVXCSP") allowed[initial] = true;
            return allowed;
        }

        private static char Upper(char c) => c >= 'a' && c <= 'z' ? (char)(c - ('a' - 'A')) :
            c < 128 ? c : char.ToUpperInvariant(c);

        private sealed class Hit
        {
            internal int Count, Start;
            internal string Heading;
            internal bool Body, Boundary;
        }

        private static bool Han(char c) => c >= '\u3400' && c <= '\u9fff';

        internal static string Normalize(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            int start = 0, end = value.Length;
            while (start < end && char.IsWhiteSpace(value[start])) start++;
            while (end > start && (char.IsWhiteSpace(value[end - 1]) || value[end - 1] == ':' || value[end - 1] == '：')) end--;
            if (end > start + 1 && ((value[start] == '【' && value[end - 1] == '】') ||
                (value[start] == '[' && value[end - 1] == ']') || (value[start] == '［' && value[end - 1] == '］')))
            {
                start++;
                end--;
                while (end > start && (char.IsWhiteSpace(value[end - 1]) || value[end - 1] == ':' || value[end - 1] == '：')) end--;
            }
            var result = new StringBuilder(end - start);
            bool gap = false;
            for (int i = start; i < end; i++)
            {
                char c = value[i];
                if (char.IsWhiteSpace(c)) { gap = true; continue; }
                if (gap && result.Length > 0 && !(Han(c) && Han(result[result.Length - 1]))) result.Append(' ');
                result.Append(Upper(c));
                gap = false;
            }
            return result.ToString();
        }

        internal static bool IsEnd(string key) => Ends.Contains(key) ||
            ((key.StartsWith("APPEND", StringComparison.Ordinal) || key.StartsWith("附录", StringComparison.Ordinal) ||
              key.StartsWith("SUPPLEMENT", StringComparison.Ordinal)) && Appendix.IsMatch(key));

        internal static bool IsStandardHeading(string key) => OtherHeadings.Contains(key) || SubmissionLength.IsKnownHeading(key);

        internal static string HeadingKey(string line) => Key(line, null);

        private static string Key(string line, Dictionary<string, Hit> aliases)
        {
            string key = Normalize(line);
            if (key.Length == 0 || aliases?.ContainsKey(key) == true || IsEnd(key) || OtherHeadings.Contains(key)) return key;
            char c = key[0];
            if (!char.IsDigit(c) && "第（(IVXCSP一二三四五六七八九十百〇零".IndexOf(c) < 0) return key;
            var prefix = Number.Match(key);
            return prefix.Success ? Normalize(key.Substring(prefix.Length)) : key;
        }

        internal static bool ContentsLine(string line)
        {
            if (line.IndexOf("..", StringComparison.Ordinal) >= 0 || line.IndexOf('…') >= 0 ||
                line.IndexOf("．．", StringComparison.Ordinal) >= 0) return true;
            int tab = line.LastIndexOf('\t');
            if (tab < 0) return false;
            int i = tab + 1;
            while (i < line.Length && char.IsWhiteSpace(line[i])) ++i;
            if (i == line.Length) return false;
            for (; i < line.Length; ++i)
                if (!char.IsDigit(line[i]) && "IVXivx".IndexOf(line[i]) < 0) return false;
            return true;
        }

        internal static List<SubmissionCheck> Inspect(string text, SubmissionPolicy policy, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var rows = new List<SubmissionCheck>();
            if (policy == null || policy.Sections.Count == 0) return rows;
            var aliases = new Dictionary<string, Hit>(StringComparer.Ordinal);
            var initials = (bool[])FixedInitials.Clone();
            var hits = new Hit[policy.Sections.Count];
            for (int index = 0; index < hits.Length; ++index)
            {
                var hit = hits[index] = new Hit();
                foreach (var alias in policy.Sections[index].Aliases)
                {
                    string key = Normalize(alias);
                    if (key.Length == 0) continue;
                    aliases.Add(key, hit);
                    if (key[0] < initials.Length) initials[key[0]] = true;
                }
            }

            text = text ?? string.Empty;
            int limit = Math.Min(text.Length, TextLimit), pos = 0, paragraphs = 0;
            bool stopped = false, incomplete = false, any = false;
            Hit pending = null;
            while (pos < limit && paragraphs++ < ParagraphLimit)
            {
                token.ThrowIfCancellationRequested();
                int start = pos;
                int end = text.IndexOfAny(Breaks, pos, limit - pos);
                if (end < 0)
                {
                    if (limit < text.Length) break;
                    end = limit;
                }
                pos = end + 1;
                if (pos < limit && text[end] == '\r' && text[pos] == '\n') ++pos;
                if (end - start > LongParagraph)
                {
                    incomplete = true;
                    continue;
                }
                while (start < end && char.IsWhiteSpace(text[start])) ++start;
                while (end > start && char.IsWhiteSpace(text[end - 1])) --end;
                if (start == end) continue;
                char initial = Upper(text[start]);
                if (end - start <= HeadingLimit && (pending != null || initial >= initials.Length || initials[initial]))
                {
                    string line = text.Substring(start, end - start);
                    if (ContentsLine(line)) continue;
                    string key = Key(line, aliases);
                    bool boundary = IsEnd(key);
                    if (aliases.TryGetValue(key, out var hit))
                    {
                        any = true;
                        if (++hit.Count == 1)
                        {
                            hit.Start = start;
                            hit.Heading = line;
                            hit.Boundary = boundary;
                        }
                        pending = hit;
                        if (!boundary) continue;
                    }
                    if (boundary) { stopped = true; break; }
                    if (OtherHeadings.Contains(key))
                    {
                        pending = null;
                        any = true;
                        continue;
                    }
                }
                any = true;
                if (pending != null) pending.Body = true;
                pending = null;
            }
            token.ThrowIfCancellationRequested();
            incomplete |= !any || (!stopped && pos < text.Length);
            if (incomplete)
                rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, "章节核验范围",
                    !any ? "未取得可判定的正文段落，请人工核对章节。" :
                    "存在超长段落或超出检查范围的正文，未确认的章节请人工核对。", blindTitle: "章节核验范围",
                    ruleId: "section.scope", blindDetail: "章节范围不完整，请在稿件内核对。"));

            bool comparable = !incomplete, ordered = true;
            int last = -1;
            for (int i = 0; i < hits.Length; ++i)
            {
                token.ThrowIfCancellationRequested();
                var hit = hits[i];
                string title = $"第 {i + 1} 项 · {policy.Sections[i].Name}";
                string safeTitle = $"必需章节 {i + 1}";
                // The instance is the slot in this profile, not a paragraph index
                // or material derived from a custom title or the source document.
                SubmissionCheck Required(SubmissionLevel level, string detail, string location = null) =>
                    new SubmissionCheck(level, title, detail, location, safeTitle, "section.required", i + 1,
                        level == SubmissionLevel.Info ? "已识别对应的章节。" :
                        level == SubmissionLevel.Attention ? "未识别到要求的独立标题，请核对稿件。" :
                        level == SubmissionLevel.Review ? "请核对标题是否重复、章节是否为空。" :
                        "未能确认完整范围，请人工核对该节。");
                if (hit.Count != 1) comparable = false;
                if (hit.Count == 0)
                {
                    rows.Add(Required(incomplete ? SubmissionLevel.Unknown : SubmissionLevel.Attention,
                        incomplete ? "已查范围未识别到独立标题，无法确认是否缺少该节。" :
                        "未在正文范围识别到独立标题。请核对章节、标题别名及分段。"));
                    continue;
                }
                if (hit.Count > 1)
                {
                    rows.Add(Required(SubmissionLevel.Review,
                        $"识别到 {hit.Count} 个对应标题，请核对重复章节、目录和中英文并列标题。"));
                    continue;
                }
                if (hit.Start < last) ordered = false;
                last = hit.Start;
                string target = text.Length <= TextLimit && hit.Heading.Length <= 100 &&
                    SubmissionReport.UniqueOffset(text, hit.Heading) == hit.Start ? hit.Heading : null;
                if (hit.Boundary)
                    rows.Add(Required(SubmissionLevel.Info, "已识别分界标题，不检查该节后文。", target));
                else if (!hit.Body)
                    rows.Add(Required(incomplete ? SubmissionLevel.Unknown : SubmissionLevel.Review,
                        incomplete ? "已识别标题，未能确认该节内容。" : "标题后未见独立正文，请核对空节、图表或分段。", target));
                else
                    rows.Add(Required(SubmissionLevel.Info, "已识别独立标题及后续文字。", target));
            }
            if (policy.OrderedSections && hits.Length >= 2)
                rows.Add(new SubmissionCheck(!comparable ? SubmissionLevel.Unknown :
                    ordered ? SubmissionLevel.Info : SubmissionLevel.Attention, "章节顺序",
                    !comparable ? "存在未识别、重复标题或不完整的检查范围，无法确认顺序。" :
                    ordered ? "已识别标题的先后顺序符合当前方案。" : "已识别标题的先后顺序与当前方案不符。", blindTitle: "章节顺序",
                    ruleId: "section.order", blindDetail: !comparable ? "章节顺序需人工核对。" :
                    ordered ? "章节顺序符合当前方案。" : "章节顺序与当前方案不符。"));
            return rows;
        }
    }
}

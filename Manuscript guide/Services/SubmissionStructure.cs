using System;
using System.Collections.Generic;


namespace Manuscript_guide.Services
{
    // Visible main-story text only. A heading is evidence of a section, never evidence of compliance.
    internal static partial class SubmissionStructure
    {
        // Work budgets, not journal limits. Never turn a truncated search into a negative finding.
        private const int TextBudget = 4000000, ParagraphBudget = 100000, AbstractBudget = 32768, KeywordBudget = 4096;

        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };

        private static readonly char[] Separators = { ':', '：', '—', '–', '.', '。', '\t' };

        internal enum Part { None, English, Chinese, Intro, Other, Refs, Keywords, Data, Interests, Authors, Funding }

        private static readonly Dictionary<string, Part> Names = BuildNames();

        private static readonly bool[] HeadingInitials = BuildHeadingInitials();

        private static readonly string[] Labels = { "关键词", "数据可用性", "利益冲突", "作者贡献", "资助信息" };

        private static readonly string[] RuleIds = {
            "summary.keywords", "statement.data", "statement.interests", "statement.contributions", "statement.funding"
        };

        internal static bool IsClosingPart(string normalized) =>
            Names.TryGetValue(normalized, out var part) && (part == Part.Data || part == Part.Interests ||
                part == Part.Authors || part == Part.Funding);

        private static Dictionary<string, Part> BuildNames()
        {
            var names = new Dictionary<string, Part>(StringComparer.OrdinalIgnoreCase);
            void Add(Part part, params string[] labels)
            {
                foreach (var label in labels) names.Add(label, part);
            }
            Add(Part.English, "abstract", "英文摘要", "english abstract");
            Add(Part.Chinese, "摘要", "中文摘要", "内容摘要");
            Add(Part.Intro, "introduction", "引言", "前言", "绪论", "正文");
            Add(Part.Other, "acknowledgments", "acknowledgements", "declarations", "supplementary information",
                "supporting information", "appendix", "graphical abstract", "致谢", "声明", "附录", "补充材料");
            Add(Part.Refs, "references", "reference", "bibliography", "works cited", "literature cited",
                "references and notes", "参考文献", "参考资料", "参考文献（references）", "references (参考文献)");
            Add(Part.Keywords, "keywords", "key words", "key-words", "index terms", "关键词", "关键字", "主题词");
            Add(Part.Data, "data availability", "data availability statement", "availability of data and materials",
                "data and materials availability", "availability of data", "data and code availability",
                "data sharing statement", "数据可用性", "数据可用性声明", "数据获取", "数据共享声明", "数据与材料可用性");
            Add(Part.Interests, "competing interests", "competing interest", "conflicts of interest", "conflict of interest",
                "conflict of interest statement", "declaration of competing interest", "declaration of competing interests",
                "declaration of interests", "declaration of conflicting interests", "competing financial interests",
                "利益冲突", "利益冲突声明", "竞争性利益", "竞争性利益声明");
            Add(Part.Authors, "author contributions", "author contribution", "authors' contributions", "authors’ contributions",
                "author contributions statement", "credit authorship contribution statement", "credit author statement",
                "作者贡献", "作者贡献声明", "作者分工", "作者贡献说明");
            Add(Part.Funding, "funding", "funding statement", "funding information", "sources of funding", "financial support",
                "基金项目", "基金资助", "资助信息", "资助声明", "资金支持", "经费来源", "基金来源", "资助");
            return names;
        }

        // Use the same vocabulary as the parser. Only reject impossible ASCII initials.
        // Other scripts and bracketed labels still go through the normal normalization.
        private static bool[] BuildHeadingInitials()
        {
            var possible = new bool[128];
            foreach (string label in Names.Keys)
                if (label[0] < possible.Length)
                    possible[char.ToUpperInvariant(label[0])] = possible[char.ToLowerInvariant(label[0])] = true;
            possible['['] = true;
            return possible;
        }

        private sealed class Evidence
        {
            internal string Target;
            internal int Start, End = -1;
            internal bool Ambiguous, Filled, Template;
        }

        internal static List<SubmissionCheck> Inspect(string text) => Inspect(text, new SubmissionPolicy());

        internal static List<SubmissionCheck> Inspect(string text, SubmissionPolicy policy)
        {
            var rows = new List<SubmissionCheck>(8);
            if (string.IsNullOrEmpty(text))
            {
                rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, "核验范围", "未读取到主文档可见文字，无法核对结构和声明。", ruleId: "summary.scope"));
                return rows;
            }
            policy = policy ?? new SubmissionPolicy();
            bool checkAbstract = policy.AbstractWords > 0 || policy.AbstractHan > 0;
            bool checkKeywords = policy.KeywordsMin > 0 || policy.KeywordsMax > 0;
            bool[] required = { policy.KeywordsMin > 0, policy.RequireData, policy.RequireInterests,
                policy.RequireContributions, policy.RequireFunding };
            bool configured = checkAbstract || checkKeywords || Array.IndexOf(required, true) >= 0;
            var hits = new Evidence[1 + (int)Part.Funding];
            int limit = Math.Min(text.Length, TextBudget);
            int pos = 0, lines = 0, active = 0;
            bool front = true, references = false, any = false;
            Evidence pending = null, keywordLine = null;
            while (pos < limit && lines++ < ParagraphBudget)
            {
                int from = pos;
                int end = text.IndexOfAny(Breaks, pos, limit - pos);
                if (end < 0)
                {
                    if (limit < text.Length) break; // Never interpret a partial heading at the budget boundary.
                    end = limit;
                }
                pos = end + 1;
                if (pos < limit && text[end] == '\r' && text[pos] == '\n') pos++;
                int start = from;
                while (start < end && char.IsWhiteSpace(text[start])) start++;
                while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
                if (start == end) continue;
                any = true;
                Part part = Heading(text, start, end, checkKeywords || checkAbstract, out int body);
                if (part == Part.Refs) { references = true; break; }
                if (part == Part.None && active == 0)
                {
                    part = Statement(text, start, end);
                    body = start;
                }
                if (keywordLine != null && part == Part.None)
                    keywordLine.Ambiguous = true; // Possible second line of a list without a reliable end.
                keywordLine = null;
                if (pending != null && part == Part.None)
                {
                    Fill(pending, text, start, end, configured);
                    if (checkKeywords && pending == hits[(int)Part.Keywords]) keywordLine = pending;
                }
                pending = null;
                if (part == Part.None) continue;

                bool summary = part == Part.English || part == Part.Chinese;
                if (active != 0)
                {
                    if (summary || part == Part.Keywords || part == Part.Intro) hits[active].End = from;
                    active = 0;
                }
                if (part == Part.Intro) { front = false; continue; }
                if (part == Part.Other || (!front && summary && !checkAbstract)) continue;
                int index = (int)part;
                var keywords = hits[(int)Part.Keywords];
                if (summary)
                {
                    if (hits[index] != null) { hits[index].Ambiguous = true; continue; }
                    bool reversed = keywords != null && hits[(int)Part.English] == null && hits[(int)Part.Chinese] == null;
                    if (reversed) keywords.Ambiguous = true;
                    hits[index] = new Evidence { Target = Anchor(text, start, end), Start = body,
                        Ambiguous = checkAbstract && (!front || reversed) };
                    if (front) active = index;
                    continue;
                }
                if (part == Part.Keywords && keywords != null) keywords.Ambiguous = true;
                if (hits[index]?.Filled == true && !hits[index].Template) continue;
                var hit = hits[index] = new Evidence { Target = Anchor(text, start, end),
                    Ambiguous = part == Part.Keywords && (!front || keywords != null) };
                if (body < end)
                {
                    Fill(hit, text, body, end, configured);
                    if (checkKeywords && part == Part.Keywords) keywordLine = hit;
                }
                else pending = hit;
            }

            bool partial = !references && pos < text.Length;
            if (partial && keywordLine != null) keywordLine.Ambiguous = true;
            if (!any && !partial)
            {
                rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, "核验范围", "主文档未见可供核对的文字。", ruleId: "summary.scope"));
                return rows;
            }
            string scope = references ? "仅查主文档可见文字，已在参考文献标题前停止。" :
                partial ? "主文档较长，仅检查开头的完整段落，未覆盖后文。" :
                "仅查主文档可见文字，未识别参考文献分界。";
            rows.Add(new SubmissionCheck(partial ? SubmissionLevel.Unknown : SubmissionLevel.Info, "核验范围",
                scope + (policy.ConfiguredOnly ? "仅对方案中明确要求的缺失项提醒，已有内容仍会核对。" :
                    "依据标题和常见声明起句查找，所需项目以目标期刊为准。"), ruleId: "summary.scope"));
            var en = hits[(int)Part.English];
            var zh = hits[(int)Part.Chinese];
            if (en == null && zh == null)
            {
                if (!policy.ConfiguredOnly || checkAbstract) rows.Add(Missing("摘要", partial).WithRule("summary.abstract"));
            }
            else
            {
                if (zh != null) rows.Add(Summary(text, zh, en == null ? "摘要" : "中文摘要", false, policy).WithRule("summary.abstract.han"));
                if (en != null) rows.Add(Summary(text, en, zh == null ? "摘要" : "英文摘要", true, policy).WithRule("summary.abstract.words"));
            }
            for (int i = 0; i < Labels.Length; i++)
            {
                var hit = hits[(int)Part.Keywords + i];
                if (policy.ConfiguredOnly && hit == null && (i == 0 ? !checkKeywords : !required[i])) continue;
                if (i == 0 && checkKeywords)
                {
                    rows.Add(Keywords(text, hit, policy.KeywordsMin, policy.KeywordsMax, partial).WithRule(RuleIds[i]));
                    continue;
                }
                if (i > 0 && configured)
                {
                    rows.Add(Declaration(Labels[i], hit, required[i], partial).WithRule(RuleIds[i]));
                    continue;
                }
                if (hit == null) { rows.Add(Missing(Labels[i], partial).WithRule(RuleIds[i])); continue; }
                bool review = !hit.Filled || hit.Template;
                string note = !hit.Filled ? "仅见标题，请核对是否需要补充内容。" :
                    hit.Template ? "内容疑似模板占位，请核对后再提交。" :
                    i == 0 ? "已识别关键词标签，请核对用词和期刊要求。" : "找到声明线索，请核对内容和适用性。";
                rows.Add(new SubmissionCheck(review ? SubmissionLevel.Review : SubmissionLevel.Info, Labels[i], note, hit.Target, ruleId: RuleIds[i]));
            }
            return rows;
        }

        private static SubmissionCheck Missing(string title, bool partial) => new SubmissionCheck(
            partial ? SubmissionLevel.Unknown : SubmissionLevel.Review, title,
            partial ? "已查范围未识别，请在余下内容中核实。" : "未见明确标识。若期刊要求，请核对正文或投稿系统。");

        private static SubmissionCheck Declaration(string title, Evidence hit, bool required, bool partial)
        {
            if (hit != null && hit.Filled && !hit.Template)
                return new SubmissionCheck(SubmissionLevel.Info, title, (required ? "期刊要求此项。" : "本方案未列为必选。") +
                    "找到声明线索，请核对内容和适用性。", hit.Target);
            if (partial)
                return new SubmissionCheck(SubmissionLevel.Unknown, title, "已查范围未见可用声明，请人工核对后文。", hit?.Target);
            if (!required && hit == null)
                return new SubmissionCheck(SubmissionLevel.Info, title, "本方案未列为必选，未识别到独立声明。");
            string reason = hit == null ? "未见明确声明" : hit.Template ? "内容疑似模板占位" : "仅见标题";
            return new SubmissionCheck(required ? SubmissionLevel.Attention : SubmissionLevel.Review, title,
                (required ? "期刊要求此项，" : "本方案未列为必选，") + reason + "。请人工核对正文或投稿系统。", hit?.Target);
        }

        private static SubmissionCheck Keywords(string text, Evidence hit, int min, int max, bool partial)
        {
            SubmissionCheck Row(SubmissionLevel level, string detail) =>
                new SubmissionCheck(level, "关键词", detail, hit?.Target);
            if (min < 0 || max < 0 || (max > 0 && min > max))
                return Row(SubmissionLevel.Unknown, "请先核对期刊的关键词数量范围。");
            string range = min > 0 && max > 0 ? (min == max ? $"{min} 个" : $"{min} 至 {max} 个") :
                min > 0 ? $"至少 {min} 个" : $"最多 {max} 个";
            if (hit?.Ambiguous == true)
                return Row(SubmissionLevel.Unknown, $"标签重复、位置或分行不明确，未计数。期刊要求{range}，请人工核对。");
            bool template = hit?.Template == true;
            int count = 0;
            if (hit?.Filled == true && !template)
                count = CountKeywords(text, hit.Start, hit.End, out template);
            if (hit?.Filled != true || template)
            {
                if (partial) return Row(SubmissionLevel.Unknown, "已查范围未见可用关键词，请人工核对后文。");
                string reason = hit == null ? "未见关键词标签" : template ? "未填写或疑似模板占位" : "仅见标题";
                return Row(min > 0 ? SubmissionLevel.Attention : SubmissionLevel.Review,
                    $"{reason}。期刊要求{range}，请人工核对。");
            }
            if (count == 0)
                return Row(SubmissionLevel.Unknown, $"分隔符或内容不明确，未计数。期刊要求{range}，请人工核对。");
            string difference = count < min ? $"，还差 {min - count} 个" :
                max > 0 && count > max ? $"，超出 {count - max} 个" : "";
            return Row(difference.Length > 0 ? SubmissionLevel.Attention : SubmissionLevel.Info,
                $"识别到 {count} 个关键词，期刊要求{range}{difference}。请人工核对分词。");
        }

        // Only split at consistent top-level separators. Never split a phrase at spaces, or
        // a technical name at a comma inside quotes or balanced brackets.
        private static int CountKeywords(string text, int start, int end, out bool template)
        {
            template = false;
            if (end - start > KeywordBudget) return 0;
            const string open = "([（【“\"", close = ")]）】”\"";
            var stack = new char[16];
            int depth = 0, count = 0, separator = 0;
            bool hasLetter = false;
            for (int i = start; i <= end; i++)
            {
                if (i < end)
                {
                    char c = text[i];
                    if (char.IsLetter(c)) hasLetter = true;
                    if (depth != 0 && stack[depth - 1] == c) { depth--; continue; }
                    int index = open.IndexOf(c);
                    if (index >= 0)
                    {
                        if (depth >= stack.Length) return 0;
                        stack[depth++] = close[index];
                        continue;
                    }
                    if (close.IndexOf(c) >= 0 || char.IsControl(c)) return 0;
                    if (depth != 0) continue;
                    int kind = c == ';' || c == '；' ? 1 : c == ',' || c == '，' || c == '、' ? 2 :
                        c == '|' || c == '｜' ? 3 : c == '•' || c == '●' ? 4 : 0;
                    if (kind == 0)
                    {
                        if (c == ':' || c == '：' || c == '。' && i + 1 < end) return 0;
                        continue;
                    }
                    if (separator != 0 && separator != kind) return 0;
                    separator = kind;
                }
                if (depth != 0) return 0;
                int stop = i;
                while (start < stop && char.IsWhiteSpace(text[start])) start++;
                while (stop > start && char.IsWhiteSpace(text[stop - 1])) stop--;
                if (start == stop) return 0;
                if (Placeholder(text, start, stop, true) || KeywordPlaceholder(text, start, stop))
                {
                    template = true;
                    return 0;
                }
                if (!hasLetter || stop - start > 160) return 0;
                count++;
                hasLetter = false;
                start = i + 1;
            }
            return count;
        }

        private static bool Latin(char c) => c >= 'a' && c <= 'z' || c >= 'A' && c <= 'Z' ||
            c >= '\u00c0' && c <= '\u024f' && char.IsLetter(c);
    }
}

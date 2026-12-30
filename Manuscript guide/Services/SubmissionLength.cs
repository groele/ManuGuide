using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // The main-story interval is deliberately narrower than Word's document count.
    // Never infer a missing boundary from the beginning or end of the text.
    internal static class SubmissionLength
    {
        private const int TextLimit = 2000000, ParagraphLimit = 50000;
        private const int ParagraphLength = 16384, HeadingLength = 256;
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        private static readonly char[] FieldMarks = { '\u0013', '\u0014', '\u0015' };
        internal enum Heading { None, Intro, Methods, Body, References, Appendix, Supplement, Captions, Statements, Thanks }

        private static readonly Dictionary<string, Heading> Fixed = BuildHeadings();
        private static readonly bool[] HeadingInitials = BuildInitials();

        // Shared closing labels and numbering prefixes, plus this module's full vocabulary.
        private static bool[] BuildInitials()
        {
            var possible = new bool[128];
            foreach (char c in "ABCDEFILMPRSVWX") possible[c] = true;
            foreach (string key in Fixed.Keys) if (key[0] < possible.Length) possible[key[0]] = true;
            return possible;
        }

        private static Dictionary<string, Heading> BuildHeadings()
        {
            var values = new Dictionary<string, Heading>(StringComparer.Ordinal);
            void Register(Heading kind, params string[] keys)
            {
                foreach (var key in keys) values.Add(key, kind);
            }
            Register(Heading.Intro, "INTRODUCTION", "引言", "绪论", "前言");
            Register(Heading.Methods, "METHODS", "MATERIALS AND METHODS", "MATERIALS & METHODS", "METHODS AND MATERIALS",
                "METHODOLOGY", "EXPERIMENTAL SECTION", "EXPERIMENTAL METHODS", "ONLINE METHODS", "STAR METHODS", "STAR★METHODS",
                "方法", "实验方法", "研究方法", "材料与方法", "材料和方法", "实验部分");
            Register(Heading.Body, "RESULTS", "RESULTS AND DISCUSSION", "RESULTS & DISCUSSION", "DISCUSSION", "CONCLUSION",
                "CONCLUSIONS", "CONCLUSIONS AND OUTLOOK", "结果", "讨论", "结果与讨论", "结果和讨论", "研究结果", "结论", "总结与展望");
            Register(Heading.Captions, "FIGURE LEGENDS", "FIGURE CAPTIONS", "TABLE LEGENDS", "TABLE CAPTIONS",
                "FIGURE AND TABLE LEGENDS", "FIGURE AND TABLE CAPTIONS", "LEGENDS TO FIGURES", "图注", "表注", "图表说明",
                "图注与表注", "图注和表注", "图片说明");
            Register(Heading.Supplement, "SUPPORTING MATERIAL", "SUPPORTING MATERIALS", "SUPPLEMENTARY DATA",
                "SUPPLEMENTARY FIGURE LEGENDS", "SUPPLEMENTARY MATERIALS AND METHODS", "SUPPLEMENTAL METHODS",
                "SUPPLEMENTAL FIGURES", "SUPPLEMENTAL TABLES", "补充数据", "补充方法", "补充图表", "补充图注", "支持信息");
            Register(Heading.Thanks, "ACKNOWLEDGEMENTS", "ACKNOWLEDGMENTS", "致谢");
            Register(Heading.Statements, "声明", "DECLARATIONS", "DECLARATION", "伦理声明", "ETHICS STATEMENT",
                "ETHICS APPROVAL", "CODE AVAILABILITY", "CODE AVAILABILITY STATEMENT", "代码可用性", "代码可用性声明");
            return values;
        }

        private static Heading StandardHeading(string key)
        {
            if (Fixed.TryGetValue(key, out var kind)) return kind;
            if (SubmissionStructure.IsClosingPart(key)) return Heading.Statements;
            if (!SubmissionSections.IsEnd(key)) return Heading.None;
            if (key.StartsWith("APPEND", StringComparison.Ordinal) || key.StartsWith("附录", StringComparison.Ordinal))
                return Heading.Appendix;
            if (key.StartsWith("SUPP", StringComparison.Ordinal) || key.StartsWith("补充", StringComparison.Ordinal))
                return Heading.Supplement;
            return Heading.References;
        }

        // Bilingual titles must be a single standalone label. Never treat a
        // sentence beginning with a heading, or a numbered caption, as a boundary.
        internal static Heading Recognize(string key)
        {
            Heading heading = StandardHeading(key);
            if (heading != Heading.None || key.Length == 0) return heading;
            int split;
            bool parens = key[key.Length - 1] == ')' || key[key.Length - 1] == '）';
            if (parens) split = key.IndexOf(key[key.Length - 1] == ')' ? '(' : '（');
            else split = key.IndexOf('/');
            if (split < 1 || split >= key.Length - (parens ? 2 : 1)) return Heading.None;
            string left = key.Substring(0, split).Trim();
            string right = key.Substring(split + 1, key.Length - split - (parens ? 2 : 1)).Trim();
            if (left.Length == 0 || right.Length == 0 || Latin(left[0]) == Latin(right[0])) return Heading.None;
            heading = StandardHeading(left);
            return heading != Heading.None && StandardHeading(right) == heading ? heading : Heading.None;
        }

        private static string Caption(Heading heading)
        {
            switch (heading)
            {
                case Heading.References: return "参考文献";
                case Heading.Appendix: return "附录";
                case Heading.Supplement: return "补充材料";
                case Heading.Captions: return "独立图注或表注";
                case Heading.Thanks: return "致谢";
                case Heading.Statements: return "文后声明";
                case Heading.Methods: return "方法";
                default: return "正文";
            }
        }

        private static List<SubmissionCheck> Unknown(string message) => new List<SubmissionCheck>
        {
            new SubmissionCheck(SubmissionLevel.Unknown, "正文字数范围", message + "本次未判定正文篇幅。", ruleId: "length.scope")
        };

        private static bool HasAddInField(string text)
        {
            for (int i = 0; (i = text.IndexOf("ADDIN ", i, StringComparison.Ordinal)) >= 0; i += 6)
                if (i == 0 || !char.IsLetterOrDigit(text[i - 1]) && text[i - 1] != '_') return true;
            return false;
        }

        internal static List<SubmissionCheck> Inspect(string text, SubmissionPolicy policy, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (policy == null || !policy.MeasureBody) return new List<SubmissionCheck>();
            if (string.IsNullOrEmpty(text) || text.Length > TextLimit)
                return Unknown("未取得可见正文或超过 200 万字符的核验范围。");
            if (text.IndexOfAny(FieldMarks) >= 0 || HasAddInField(text) ||
                text.IndexOf('_') >= 0 &&
                (text.IndexOf("CSL_CITATION", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 text.IndexOf("CSL_BIBLIOGRAPHY", StringComparison.OrdinalIgnoreCase) >= 0))
                return Unknown("发现域码或文献管理器数据，请先切换为显示域结果。");
            try { return InspectBody(text, policy, token); }
            catch (RegexMatchTimeoutException) { return Unknown("标题过于复杂，无法确认正文边界。"); }
        }

        private static List<SubmissionCheck> InspectBody(string text, SubmissionPolicy policy, CancellationToken token)
        {
            var aliases = new Dictionary<string, Heading>(StringComparer.Ordinal);
            var unclassified = new HashSet<string>(StringComparer.Ordinal);
            int intros = 0;
            foreach (var section in policy.Sections)
            {
                token.ThrowIfCancellationRequested();
                Heading group = Heading.None;
                var keys = new List<string>(section.Aliases.Count);
                foreach (string alias in section.Aliases)
                {
                    string key = SubmissionSections.HeadingKey(alias);
                    keys.Add(key);
                    Heading heading = Recognize(key);
                    if (heading == Heading.None) continue;
                    if (group != Heading.None && group != heading)
                        return Unknown("同一组章节别名指向不同的统计边界，请核对章节设置。");
                    group = heading;
                }
                if (group == Heading.None)
                {
                    if (policy.HasBodyScope)
                        foreach (string key in keys) if (key.Length != 0) unclassified.Add(key);
                    continue;
                }
                if (group == Heading.Intro && ++intros > 1)
                    return Unknown("多组章节都可能表示引言，请统一引言别名。");
                foreach (string key in keys)
                {
                    if (key.Length == 0 || aliases.TryGetValue(key, out var prior) && prior != group)
                        return Unknown("章节别名无效或与其他标题冲突，请核对章节设置。");
                    aliases[key] = group;
                }
            }

            var possible = aliases.Count == 0 ? HeadingInitials : (bool[])HeadingInitials.Clone();
            foreach (string key in aliases.Keys) if (key[0] < possible.Length) possible[key[0]] = true;
            if (unclassified.Count > 0)
            {
                if (aliases.Count == 0) possible = (bool[])HeadingInitials.Clone();
                foreach (string key in unclassified)
                {
                    if (aliases.ContainsKey(key)) return Unknown("章节别名重复，无法划分统计范围。");
                    if (key[0] < possible.Length) possible[key[0]] = true;
                }
            }

            int from = -1, until = -1, paragraphs = 0, startLine = 0, endLine = 0;
            Heading endHeading = Heading.None;
            bool inAppendix = false, includesMethods = false;
            // Disjoint slices of the immutable input. No concatenation, no per-paragraph list,
            // and at most one tokenization of each counted or explicitly excluded character.
            int methodStart = -1, methodEnd = -1, methodLine = 0, lastMethodLine = 0;
            int captionStart = -1, captionLine = 0, captionBlocks = 0, captionWords = 0, captionHan = 0;
            bool CloseCaptions(int end)
            {
                Count(text, captionStart, end, token, out int cw, out int ch);
                captionStart = -1;
                if (cw + ch == 0) return false;
                captionWords += cw;
                captionHan += ch;
                captionBlocks++;
                return true;
            }
            // Continue checking for a second introduction even after a candidate end,
            // so a contents page or a second manuscript cannot yield a clean verdict.
            for (int pos = 0; pos < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int first = pos, last = text.IndexOfAny(Breaks, pos);
                if (last < 0) last = text.Length;
                pos = last + 1;
                if (pos < text.Length && text[last] == '\r' && text[pos] == '\n') pos++;
                if (++paragraphs > ParagraphLimit || last - first > ParagraphLength)
                    return Unknown("超过 5 万段或单段超过 16384 个字符，无法确认完整范围。");
                while (first < last && char.IsWhiteSpace(text[first])) first++;
                while (last > first && char.IsWhiteSpace(text[last - 1])) last--;
                if (first == last || last - first > HeadingLength) continue;
                char initial = text[first];
                if (initial < 128 && Latin(initial) && !possible[char.ToUpperInvariant(initial)]) continue;
                string line = text.Substring(first, last - first);
                if (SubmissionSections.ContentsLine(line)) continue;
                string key = SubmissionSections.HeadingKey(line);
                var heading = aliases.Count != 0 && aliases.TryGetValue(key, out var mapped) ? mapped : Recognize(key);
                if (heading == Heading.None)
                {
                    if ((captionStart >= 0 || methodStart >= 0 && methodEnd < 0) && unclassified.Contains(key))
                        return Unknown($"第 {paragraphs} 段为自定义章节，无法确认方法或图表注的结束位置，请补充对应的标准标题别名。");
                    continue;
                }
                if (captionStart >= 0 && !CloseCaptions(first))
                    return Unknown($"第 {captionLine} 段后的图表注缺少可统计正文。");
                if (methodStart >= 0 && methodEnd < 0)
                {
                    methodEnd = first;
                    lastMethodLine = paragraphs - 1;
                }
                if (heading == Heading.Intro)
                {
                    if (from >= 0) return Unknown("识别到多个引言标题，请核对目录、双语并列标题或分章结构。");
                    from = pos;
                    startLine = paragraphs;
                }
                else if (heading == Heading.Methods || heading == Heading.Body)
                {
                    if (until >= 0 && !inAppendix)
                        return Unknown($"第 {endLine} 段遇到{Caption(endHeading)}标题，第 {paragraphs} 段又出现{Caption(heading)}章节。请核对后置章节是否计入正文。");
                    if (from >= 0 && until < 0 && heading == Heading.Methods)
                    {
                        includesMethods = true;
                        if (policy.ExcludeMethods)
                        {
                            if (methodStart >= 0)
                                return Unknown("发现多个独立方法标题，无法确认应排除的章节。");
                            methodStart = first;
                            methodLine = paragraphs;
                        }
                    }
                }
                else
                {
                    if (heading == Heading.Supplement || heading == Heading.Appendix) inAppendix = true;
                    if (heading == Heading.Captions && policy.IncludeCaptions && !inAppendix)
                    {
                        if (from < 0) return Unknown("图表注总标题在引言之前，请核对目录及章节顺序。");
                        captionStart = pos;
                        captionLine = paragraphs;
                    }
                    if (from < 0)
                    {
                        if (inAppendix || heading == Heading.References)
                            return Unknown("文献、补充材料或附录标题在引言之前，请核对目录和章节顺序。");
                    }
                    else if (until < 0)
                    {
                        until = first;
                        endLine = paragraphs;
                        endHeading = heading;
                    }
                }
            }
            if (from < 0) return Unknown("未找到唯一独立的引言、绪论、前言、Introduction 或对应别名。");
            if (until < 0) return Unknown("引言后缺少独立的致谢、声明、图注、表注、参考文献、附录或补充材料等文后标题。");
            if (captionStart >= 0 && !CloseCaptions(text.Length))
                return Unknown($"第 {captionLine} 段后的图表注缺少可统计正文。");
            if (policy.IncludeCaptions && captionBlocks == 0)
                return Unknown("未找到独立图注或表注总标题。文内的图号、单个图题和附录不能代替这个标题。");
            if (policy.ExcludeMethods && (methodStart < from || methodEnd < methodStart || methodEnd > until))
                return Unknown("未能确认正文内的独立方法章节，请核对标题及别名。");

            int words, han, methodWords = 0, methodHan = 0;
            if (policy.ExcludeMethods)
            {
                Count(text, from, methodStart, token, out words, out han);
                Count(text, methodStart, methodEnd, token, out methodWords, out methodHan);
                Count(text, methodEnd, until, token, out int tailWords, out int tailHan);
                words += tailWords;
                han += tailHan;
            }
            else Count(text, from, until, token, out words, out han);
            if (words + han == 0) return Unknown("所选正文范围内未识别到英文词或汉字。");
            words += captionWords;
            han += captionHan;

            var rows = new List<SubmissionCheck>(3);
            void Add(int max, int count, string title, string unit, string rule)
            {
                if (max <= 0) return;
                if (count == 0)
                {
                    rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, title,
                        $"未识别到{unit}，请核对稿件语言和计数口径。", ruleId: rule));
                    return;
                }
                rows.Add(new SubmissionCheck(count > max ? SubmissionLevel.Attention : SubmissionLevel.Info, title,
                    $"估算约 {count} 个{unit}，上限 {max} 个" + (count > max ? $"，超出 {count - max} 个。" : "。"), ruleId: rule));
            }
            Add(policy.BodyWords, words, "英文正文字数", "英文词", "length.words");
            Add(policy.BodyHan, han, "中文正文字数", "汉字", "length.han");
            if (policy.BodyWords == 0 && policy.BodyHan == 0)
                rows.Add(new SubmissionCheck(SubmissionLevel.Info, "正文篇幅估算",
                    $"约 {words} 个英文词、{han} 个汉字，未设置上限。", ruleId: "length.estimate"));
            // Report numeric positions and fixed categories only. Section names
            // or their configured aliases may identify the manuscript or author.
            rows.Add(new SubmissionCheck(SubmissionLevel.Info, "正文字数范围",
                $"第 {startLine} 段引言标题后至第 {endLine} 段{Caption(endHeading)}标题前，不含两端标题。" +
                "按可见文字的换行和单元格分隔计段。小标题、行内图注和表格文字随所在章节统计。" +
                (policy.ExcludeMethods
                    ? $"已排除第 {methodLine} 至 {lastMethodLine} 段方法章节（含标题），共 {methodWords} 个英文词、{methodHan} 个汉字。"
                    : includesMethods ? "已计入方法章节。" : "") +
                (policy.IncludeCaptions
                    ? $"另计入 {captionBlocks} 组独立图表注（不含总标题），共 {captionWords} 个英文词、{captionHan} 个汉字。"
                    : "") +
                (policy.BodyWords > 0 || policy.BodyHan == 0 ? "英文词内连字符和撇号不拆分，不计纯数字。" : "") +
                "请按期刊口径复核。", ruleId: "length.scope"));
            return rows;
        }

        private static bool Latin(char c) => c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z' ||
            (c >= '\u00c0' && c <= '\u024f' || c >= '\u1e00' && c <= '\u1eff') && char.IsLetter(c);

        internal static bool IsCaptionHeading(string key) => Recognize(key) == Heading.Captions;

        internal static bool IsKnownHeading(string key) => Recognize(key) != Heading.None;

        internal static void Count(string text, int from, int end, CancellationToken token, out int words, out int han)
        {
            words = han = 0;
            bool inWord = false;
            for (int i = from; i < end; i++)
            {
                if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                char c = text[i];
                if (Latin(c))
                {
                    if (!inWord) words++;
                    inWord = true;
                    continue;
                }
                if (inWord && (char.IsDigit(c) || c >= '\u0300' && c <= '\u036f' ||
                    (c == '\'' || c == '’' || c == '-' || c == '‐' || c == '‑') && i + 1 < end && Latin(text[i + 1])))
                    continue;
                inWord = false;
                if (c >= '\u3400' && c <= '\u4dbf' || c >= '\u4e00' && c <= '\u9fff' || c >= '\uf900' && c <= '\ufaff')
                    han++;
                else if (char.IsSurrogatePair(text, i))
                {
                    int code = char.ConvertToUtf32(text, i++);
                    if (code >= 0x20000 && code <= 0x2fa1f || code >= 0x30000 && code <= 0x323af) han++;
                }
            }
            token.ThrowIfCancellationRequested();
        }
    }
}

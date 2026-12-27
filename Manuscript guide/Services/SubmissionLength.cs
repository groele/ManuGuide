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
        private static readonly string[] Starts = { "INTRODUCTION", "引言", "绪论" };
        private const string Scope = "从引言标题后至首个可识别的文后独立标题前，不含两端标题。计入区间内小标题、图注和表格的可见文字。请按期刊口径复核。";

        private static bool Closing(string key) => SubmissionSections.IsEnd(key) ||
            SubmissionStructure.IsClosingPart(key) || key == "ACKNOWLEDGEMENTS" || key == "ACKNOWLEDGMENTS" ||
            key == "致谢" || key == "声明" || key == "DECLARATIONS" || key == "DECLARATION" ||
            key == "伦理声明" || key == "ETHICS STATEMENT" || key == "ETHICS APPROVAL" ||
            key == "参考文献(REFERENCES)" || key == "REFERENCES（参考文献）";

        private static List<SubmissionCheck> Unknown(string message) => new List<SubmissionCheck>
        {
            new SubmissionCheck(SubmissionLevel.Unknown, "正文字数范围", message + "未比对正文字数上限。", ruleId: "length.scope")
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
            if (policy == null || policy.BodyWords <= 0 && policy.BodyHan <= 0) return new List<SubmissionCheck>();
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
            var starts = new HashSet<string>(Starts, StringComparer.Ordinal);
            int groups = 0;
            foreach (var section in policy.Sections)
            {
                bool intro = false;
                foreach (string alias in section.Aliases)
                    if (Array.IndexOf(Starts, SubmissionSections.HeadingKey(alias)) >= 0) { intro = true; break; }
                if (!intro) continue;
                if (++groups > 1) return Unknown("多组章节都可能表示引言，请统一引言别名。");
                foreach (string alias in section.Aliases)
                {
                    string key = SubmissionSections.HeadingKey(alias);
                    if (key.Length == 0 || Closing(key)) return Unknown("引言别名无效或与文后标题冲突，请调整章节设置。");
                    starts.Add(key);
                }
            }

            // Skip unambiguous prose before allocating a normalized heading. Preserve
            // all numbering, wrappers, non-ASCII prefixes and custom alias initials.
            var possible = new bool[128];
            foreach (char c in "ABCDEFILMPRSVWX") possible[c] = true;
            foreach (string alias in starts)
                if (alias.Length != 0 && alias[0] < possible.Length) possible[alias[0]] = true;

            int from = -1, until = -1, paragraphs = 0;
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
                if (starts.Contains(key))
                {
                    if (from >= 0) return Unknown("识别到多个引言标题，请核对目录、双语并列标题或分章结构。");
                    from = pos;
                }
                else if (until < 0 && Closing(key))
                {
                    if (from >= 0) until = first;
                    else if (SubmissionSections.IsEnd(key)) return Unknown("文献或附录标题在引言之前，请核对目录和章节顺序。");
                }
            }
            if (from < 0) return Unknown("未找到唯一独立的引言、绪论、Introduction 或对应别名。");
            if (until < 0) return Unknown("引言后缺少独立的致谢、声明、参考文献、附录或补充材料等文后标题。");
            Count(text, from, until, token, out int words, out int han);
            if (words + han == 0) return Unknown("两个标题之间未识别到英文词或汉字。");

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
            rows.Add(new SubmissionCheck(SubmissionLevel.Info, "正文字数范围",
                Scope + (policy.BodyWords > 0 ? "英文按拉丁字母词估算，词内连字符和撇号不拆分，不计纯数字。" : ""), ruleId: "length.scope"));
            return rows;
        }

        private static bool Latin(char c) => c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z' ||
            (c >= '\u00c0' && c <= '\u024f' || c >= '\u1e00' && c <= '\u1eff') && char.IsLetter(c);

        private static void Count(string text, int from, int end, CancellationToken token, out int words, out int han)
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

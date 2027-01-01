using System;


namespace Manuscript_guide.Services
{
    internal static partial class SubmissionStructure
    {
        private static bool KeywordPlaceholder(string text, int start, int end)
        {
            while (end > start && "].。】>".IndexOf(text[end - 1]) >= 0) end--;
            if (end - start > 48) return false;
            while (end > start && char.IsDigit(text[end - 1])) end--;
            string label = text.Substring(start, end - start).Trim('[', '【', '<', ' ', '_', '-');
            return label.Equals("keyword", StringComparison.OrdinalIgnoreCase) ||
                label.Equals("key word", StringComparison.OrdinalIgnoreCase) ||
                label.Equals("none", StringComparison.OrdinalIgnoreCase) ||
                label.Equals("n/a", StringComparison.OrdinalIgnoreCase) ||
                label.Equals("not applicable", StringComparison.OrdinalIgnoreCase) ||
                label == "关键词" || label == "关键字" || label == "无" || label == "暂无" || label == "不适用";
        }

        private static SubmissionCheck Summary(string text, Evidence hit, string title, bool english, SubmissionPolicy policy)
        {
            if (hit.Ambiguous || hit.End < 0 || hit.End - hit.Start > AbstractBudget)
                return new SubmissionCheck(SubmissionLevel.Unknown, title, hit.End - hit.Start > AbstractBudget
                    ? "摘要区段较长，未估算长度，请核实正文边界。"
                    : "找到摘要标题，未能确认唯一的正文边界，未估算长度。", hit.Target);
            int from = hit.Start, end = hit.End;
            while (from < end && char.IsWhiteSpace(text[from])) from++;
            while (end > from && char.IsWhiteSpace(text[end - 1])) end--;
            int max = english ? policy.AbstractWords : policy.AbstractHan;
            if (from == end || Placeholder(text, from, end, max > 0))
                return new SubmissionCheck(SubmissionLevel.Review, title, "摘要为空或疑似模板，请核实正文。", hit.Target);
            int words = 0, han = 0;
            bool inWord = false;
            for (int i = from; i < end; ++i)
            {
                char c = text[i];
                if (Latin(c))
                {
                    if (!inWord) words++;
                    inWord = true;
                    continue;
                }
                if (inWord && (char.IsDigit(c) || ((c == '\'' || c == '’' || c == '-' || c == '‑') &&
                    i + 1 < end && Latin(text[i + 1])))) continue;
                inWord = false;
                if (c >= '\u3400' && c <= '\u4dbf' || c >= '\u4e00' && c <= '\u9fff' || c >= '\uf900' && c <= '\ufaff')
                    han++;
                else if (char.IsSurrogatePair(text, i))
                {
                    int code = char.ConvertToUtf32(text, i++);
                    if (code >= 0x20000 && code <= 0x2fa1f || code >= 0x30000 && code <= 0x323af) han++;
                }
            }
            if (words == 0 && han == 0)
                return new SubmissionCheck(SubmissionLevel.Unknown, title, "无法可靠估算英文词数或汉字数。", hit.Target);
            if (max > 0)
            {
                if (english ? han > 0 : han == 0 || words > han)
                    return new SubmissionCheck(SubmissionLevel.Unknown, title,
                        "摘要语言与标题不符或中英文混排，未比对上限，请人工核对。", hit.Target);
                int count = english ? words : han;
                string unit = english ? "个英文词" : "个汉字";
                string extra = count > max ? $"，超出 {count - max} {unit}" : "";
                return new SubmissionCheck(count > max ? SubmissionLevel.Attention : SubmissionLevel.Info, title,
                    $"约 {count} {unit}，期刊上限 {max} {unit}{extra}。请按期刊口径人工核对。", hit.Target);
            }
            string counts = (words > 0 ? $"{words} 个英文词" : "") +
                (words > 0 && han > 0 ? "、" : "") + (han > 0 ? $"{han} 个汉字" : "");
            return new SubmissionCheck(SubmissionLevel.Info, title, "约 " + counts + "，请按期刊口径核实。", hit.Target);
        }

        private static void Fill(Evidence hit, string text, int start, int end, bool configured)
        {
            hit.Start = start;
            hit.End = end;
            hit.Filled = true;
            hit.Template = Placeholder(text, start, end, configured);
        }

        private static bool Placeholder(string text, int start, int end, bool configured)
        {
            if (!configured && end - start > 250) return false;
            string s = text.Substring(start, Math.Min(250, end - start)).Trim(' ', '\t', '.', '。', '[', ']', '<', '>', '【', '】', '…', '_');
            if (configured && (s.StartsWith("Click or tap here", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("Type your ", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("Abstract goes here", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("单击或点击此处", StringComparison.Ordinal) || s.StartsWith("在此输入", StringComparison.Ordinal) ||
                s.StartsWith("请在此", StringComparison.Ordinal) || s.StartsWith("此处填写", StringComparison.Ordinal) ||
                s == "待定")) return true;
            return s.Length == 0 || s.Equals("TBD", StringComparison.OrdinalIgnoreCase) ||
                s.Equals("TODO", StringComparison.OrdinalIgnoreCase) || s.Equals("XXX", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("Insert ", StringComparison.OrdinalIgnoreCase) || s.StartsWith("Enter ", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("Please provide", StringComparison.OrdinalIgnoreCase) || s.StartsWith("请填写", StringComparison.Ordinal) ||
                s.StartsWith("待补", StringComparison.Ordinal) || s.StartsWith("待填", StringComparison.Ordinal);
        }

        private static string Anchor(string text, int start, int end)
        {
            int length = Math.Min(80, end - start);
            for (int i = 0; i < length; i++)
                if (char.IsControl(text[start + i])) { length = i; break; }
            if (length == 0) return null;
            if (char.IsHighSurrogate(text[start + length - 1])) length--;
            return text.Substring(start, length);
        }

        internal static Part Heading(string text, int start, int end, bool extended, out int body)
        {
            body = end;
            int p = start;
            if (char.IsDigit(text[p]))
            {
                while (p < end && p - start < 10 && (char.IsDigit(text[p]) || text[p] == '.')) p++;
                if (p < end && char.IsLetter(text[p]) && text[p - 1] != '.') return Part.None;
                if (p < end && (text[p] == '、' || text[p] == ')')) p++;
                while (p < end && char.IsWhiteSpace(text[p])) p++;
            }
            else if ("IVX一二三四五六七八九十".IndexOf(text[p]) >= 0)
            {
                int n = p + 1;
                while (n < end && n - p < 7 && "IVX一二三四五六七八九十".IndexOf(text[n]) >= 0) n++;
                if (n < end && (text[n] == '.' || text[n] == '、'))
                {
                    p = n + 1;
                    while (p < end && char.IsWhiteSpace(text[p])) p++;
                }
            }
            if (p >= end || (text[p] < HeadingInitials.Length && !HeadingInitials[text[p]])) return Part.None;
            int length = Math.Min(72, end - p);
            char bracket = text[p] == '【' ? '】' : text[p] == '[' ? ']' : '\0';
            int split = bracket == '\0' ? text.IndexOfAny(Separators, p, length) : text.IndexOf(bracket, p, length);
            if (extended && bracket == '\0' && (text[p] == 'K' || text[p] == 'k' || text[p] == 'I' || text[p] == 'i'))
            {
                int dash = text.IndexOf(" - ", p, length, StringComparison.Ordinal);
                if (dash >= 0 && (split < 0 || dash < split)) split = dash + 1;
            }
            if (split < 0 && (end - p > length || bracket != '\0')) return Part.None;
            int stop = split < 0 ? end : split;
            if (bracket != '\0') p++;
            if (stop <= p) return Part.None;
            string label = text.Substring(p, stop - p).Trim();
            if (label.Length == 0) return Part.None;
            if (label[0] >= '\u3400') label = label.Replace(" ", "").Replace("\u3000", "");
            else label = label.Replace('\u00a0', ' ').Replace('\u202f', ' ');
            if (!Names.TryGetValue(label, out var kind)) return Part.None;
            if (split >= 0)
            {
                body = split + 1;
                if (bracket != '\0' && body < end && (text[body] == ':' || text[body] == '：')) body++;
                while (body < end && char.IsWhiteSpace(text[body])) body++;
                if (body < end)
                {
                    // Dot leaders and tab-separated page numbers commonly belong to a table of contents.
                    bool keyword = extended && kind == Part.Keywords;
                    if (text[split] == '\t' && char.IsDigit(text[body]) &&
                        (!keyword || body + 1 == end || !char.IsLetter(text[body + 1]))) return Part.None;
                    if (text[split] == '.' && ((kind != Part.English && !keyword) || body == split + 1 || text[body] == '.'))
                        return Part.None;
                    if (kind == Part.Refs && text[body] != '[' && !char.IsDigit(text[body])) return Part.None;
                }
            }
            return kind;
        }

        private static Part Statement(string text, int start, int end)
        {
            if (end - start > 700) return Part.None;
            bool Begins(string prefix) => end - start >= prefix.Length &&
                string.Compare(text, start, prefix, 0, prefix.Length, StringComparison.OrdinalIgnoreCase) == 0;
            switch (char.ToLowerInvariant(text[start]))
            {
                case 't':
                    // Discard unrelated prose before trying every long template.
                    if (Begins("The authors "))
                    {
                        if (Begins("The authors declare no competing interests") || Begins("The authors declare no competing financial interests") ||
                            Begins("The authors declare no conflict of interest") || Begins("The authors declare no conflicts of interest") ||
                            Begins("The authors declare that they have no competing interests") || Begins("The authors have no conflicts of interest"))
                            return Part.Interests;
                        break;
                    }
                    if (Begins("The data "))
                    {
                        if ((Begins("The data supporting the findings of this ") || Begins("The data that support the findings of this ")) &&
                            (text.IndexOf("available", start, end - start, StringComparison.OrdinalIgnoreCase) >= 0 ||
                             text.IndexOf("deposited", start, end - start, StringComparison.OrdinalIgnoreCase) >= 0)) return Part.Data;
                        break;
                    }
                    if (!Begins("This ")) break;
                    if (Begins("This work was supported by ") || Begins("This research was supported by ") ||
                        Begins("This work was supported in part by ") || Begins("This work was funded by ") ||
                        Begins("This research was funded by ") || Begins("This research received no external funding"))
                        return Part.Funding;
                    break;
                case 'd':
                    if (Begins("Data are available from ") || Begins("Data are available upon ")) return Part.Data;
                    break;
                case '作':
                case '所':
                    if (Begins("作者声明无利益冲突") || Begins("所有作者声明不存在利益冲突")) return Part.Interests;
                    break;
                case '本':
                    if (Begins("本研究由") && text.IndexOf("资助", start, end - start, StringComparison.Ordinal) >= 0)
                        return Part.Funding;
                    break;
            }
            return Part.None;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // These are visible results, not Word field codes. No document access or write actions.
    // The separate consistency scanner uses the same expressions on scannable spans.
    internal static class SubmissionReadiness
    {
        internal const string DraftPattern =
            @"(?<![a-zA-Z0-9_])(?:TODO|FIXME|TBD)(?![a-zA-Z0-9_])" +
            @"|(?i:\[(?:ref|citation needed|insert (?:figure|table) here|\?{1,3})\])" +
            @"|(?:【(?:待补充|待确认|待核实|待修改|补引用|待插图)】|\[(?:待补充|待确认|待核实|待修改|补引用|待插图)\])";
        internal const string BrokenPattern =
            @"(?<![a-z0-9_])Error[!！][ \t\u00A0]{0,8}(?:Reference[ \t\u00A0]{1,8}source[ \t\u00A0]{1,8}not[ \t\u00A0]{1,8}found|Bookmark[ \t\u00A0]{1,8}not[ \t\u00A0]{1,8}defined)(?![a-z0-9_])[.。]?" +
            @"|错误[！!][ \t\u00A0\u3000]{0,8}(?:未找到引用源|找不到引用源|未定义书签|书签未定义)[.。]?";
        private static readonly Regex Broken = At(BrokenPattern, RegexOptions.IgnoreCase);
        private static readonly Regex Draft = At(DraftPattern, RegexOptions.None);
        private static readonly Regex Template = At(
            @"(?<![a-z0-9_])Click or tap here to enter text(?![a-z0-9_])\.?" +
            @"|单击或点击此处输入文字。?|单击或点击此处输入文本。?" +
            @"|\[(?:insert (?:grant number|author name|affiliation|title|abstract)|author name here|请输入(?:作者姓名|单位名称|基金编号))\]",
            RegexOptions.IgnoreCase);

        private static Regex At(string pattern, RegexOptions options) =>
            new Regex(@"\G(?:" + pattern + ")", options | RegexOptions.CultureInvariant | RegexOptions.Compiled,
                TimeSpan.FromMilliseconds(200));

        private sealed class Hits
        {
            internal int Count;
            internal string First;
            private readonly List<int> locations = new List<int>(4);

            internal void Record(Match hit, int paragraph)
            {
                if (++Count == 1) First = hit.Value;
                if (locations.Count < 4 && (locations.Count == 0 || locations[locations.Count - 1] != paragraph))
                    locations.Add(paragraph);
            }

            internal SubmissionCheck Row(string id, string title, string hint, SubmissionLevel level)
            {
                if (Count == 0) return new SubmissionCheck(SubmissionLevel.Info, title,
                    "未检出常见标记。", ruleId: id);
                string where = string.Join("、", locations);
                return new SubmissionCheck(level, title,
                    $"共 {Count} 处。可见文本第 {where} 段" + (locations.Count == 4 && Count > 4 ? "等。" : "。") + hint,
                    Count == 1 ? First : null, ruleId: id);
            }
        }

        internal static List<SubmissionCheck> Inspect(string text, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(text) || text.Length > 2000000)
                return new List<SubmissionCheck> { new SubmissionCheck(SubmissionLevel.Unknown, "交稿残留",
                    "未读取到可见文字或超出 200 万字符范围。", ruleId: "readiness.scope") };
            var broken = new Hits();
            var draft = new Hits();
            var template = new Hits();
            int paragraph = 1, probes = 0;
            bool incomplete = false;
            try
            {
                // Reject impossible starts without invoking the regex engine on every
                // word or numeric citation. Each expression must match at this offset.
                for (int i = 0; i < text.Length; ++i)
                {
                    if ((i & 2047) == 0) token.ThrowIfCancellationRequested();
                    char c = text[i];
                    if (c == '\r' || c == '\n' || c == '\v' || c == '\f' || c == '\u2028' || c == '\u2029')
                    {
                        if (c != '\n' || i == 0 || text[i - 1] != '\r') paragraph++;
                        continue;
                    }
                    if (i + 1 == text.Length) break;
                    char n = text[i + 1];
                    bool error = c == '错' && n == '误' || (c == 'E' || c == 'e') && (n == 'r' || n == 'R');
                    bool mark = c == 'T' && (n == 'O' || n == 'B') || c == 'F' && n == 'I' ||
                        c == '【' || c == '[' && (n < '0' || n > '9');
                    bool form = c == '单' && n == '击' || (c == 'C' || c == 'c') && (n == 'l' || n == 'L') ||
                        c == '[' && (n == 'i' || n == 'I' || n == 'A' || n == 'a' || n == '请');
                    if (!error && !mark && !form) continue;
                    if (++probes > 50000) { incomplete = true; break; }
                    if (error)
                    {
                        var hit = Broken.Match(text, i);
                        if (hit.Success) broken.Record(hit, paragraph);
                    }
                    if (mark)
                    {
                        var hit = Draft.Match(text, i);
                        if (hit.Success) draft.Record(hit, paragraph);
                    }
                    if (form)
                    {
                        var hit = Template.Match(text, i);
                        if (hit.Success) template.Record(hit, paragraph);
                    }
                }
            }
            catch (RegexMatchTimeoutException) { incomplete = true; }

            token.ThrowIfCancellationRequested();
            var rows = new List<SubmissionCheck>(3);
            if (!incomplete || broken.Count > 0)
                rows.Add(broken.Row("readiness.reference", "交叉引用报错",
                    "请核对书签和题注，再在 Word 中更新对应的域。", SubmissionLevel.Attention));
            if (!incomplete || draft.Count > 0)
                rows.Add(draft.Row("readiness.draft", "草稿标记",
                    "请核对待补文字、引用占位或待插图标记。专业缩写可保留。", SubmissionLevel.Review));
            if (!incomplete || template.Count > 0)
                rows.Add(template.Row("readiness.template", "模板提示语",
                    "请核实作者、单位、资助或其他模板内容是否填写完整。", SubmissionLevel.Review));
            if (incomplete)
                rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, "交稿残留检查范围",
                    "文字候选过多或匹配超时，仅列出已发现的标记。请分段复查。", ruleId: "readiness.scope"));
            return rows;
        }
    }
}

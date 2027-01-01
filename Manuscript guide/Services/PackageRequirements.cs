using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Counts always refer to user-selected roles. A missing selection, an unreadable
    // file and a possible misclassification need different actions from the author.
    internal sealed class PackageRequirements
    {
        private readonly IReadOnlyDictionary<PackageRole, (int Min, int Max)> rules;
        private readonly Dictionary<PackageRole, int> read = new Dictionary<PackageRole, int>();
        private readonly Dictionary<string, string> first = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly List<PackageFinding> warnings = new List<PackageFinding>();
        private readonly IReadOnlyList<PackageInput> files;
        internal bool CanCompareAbsences { get; private set; } = true;

        internal PackageRequirements(SubmissionPolicy policy, IReadOnlyList<PackageInput> inputs)
        {
            rules = policy.FileRules;
            files = inputs;
        }

        internal static string Describe(PackageRole role, int min, int max)
        {
            string label = PackageAudit.RoleName(role);
            if (max == 0) return "不接收" + label;
            if (min == 0) return $"{label}可选，最多 {max} 份";
            return min == max ? $"{label} {min} 份" : $"{label} {min}–{max} 份";
        }

        // A local preview deliberately avoids reading any files until the user runs the check.
        internal string Preview()
        {
            var lines = new List<string> { "期刊交稿要求 · 按已选角色预览，尚未读取文件" };
            foreach (var rule in rules.OrderBy(pair => pair.Key))
            {
                var (min, max) = rule.Value;
                int count = files.Count(item => item.Role == rule.Key);
                string status = count < min ? $"还缺 {min - count} 份" :
                    count > max ? $"超出 {count - max} 份" : count == 0 ? "未选" : "数量符合";
                lines.Add($"{Describe(rule.Key, min, max)}　已选 {count} 份 · {status}");
            }
            return string.Join(Environment.NewLine, lines);
        }

        internal void Inspect(PackageRole role, string name, string text, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            read.TryGetValue(role, out int prior);
            read[role] = prior + 1;

            // Only a complete, recognizable first heading suggests a different role.
            // Never treat the filename, body mentions, or an absent heading as evidence.
            var indicated = HeadingRole(text);
            if (indicated.HasValue && indicated.Value != role)
            {
                warnings.Add(new PackageFinding("Review", name + " · 文件角色待确认",
                    $"首行标题更像{PackageAudit.RoleName(indicated.Value)}。请核对文件内容，必要时在列表中更改角色。"));
                CanCompareAbsences = false;
            }
            if (files.Count < 2) return;
            string key = VisibleTextKey(text, token);
            if (!first.TryGetValue(key, out var previous)) first.Add(key, name);
            else
            {
                warnings.Add(new PackageFinding("Review", name + " · 可见文字重复",
                    $"与{previous}的可见正文在合并空白后相同。请核对是否重复选择或角色有误，图片和版式可能不同。"));
                CanCompareAbsences = false;
            }
        }

        private static PackageRole? HeadingRole(string text)
        {
            int start = 0;
            while (start < text.Length && start < 512 && char.IsWhiteSpace(text[start])) start++;
            if (start >= text.Length || start >= 512) return null;
            int end = start;
            while (end < text.Length && "\r\n\v\f\u2028\u2029".IndexOf(text[end]) < 0)
                if (++end - start > 96) return null;
            switch (SubmissionSections.Normalize(text.Substring(start, end - start)))
            {
                case "FIGURE LEGENDS": case "FIGURE CAPTIONS": case "TABLE CAPTIONS": case "TABLE LEGENDS":
                case "图注": case "图表说明": case "图表标题": case "表注": return PackageRole.Captions;
                case "SUPPLEMENTARY MATERIAL": case "SUPPLEMENTARY MATERIALS": case "SUPPLEMENTAL MATERIAL":
                case "SUPPLEMENTARY INFORMATION": case "SUPPORTING INFORMATION": case "SUPPLEMENTAL INFORMATION":
                case "补充材料": case "补充信息": case "补充资料": return PackageRole.Supplement;
                case "RESPONSE TO REVIEWERS": case "RESPONSE TO THE REVIEWERS": case "RESPONSES TO REVIEWERS":
                case "RESPONSE LETTER": case "POINT-BY-POINT RESPONSE": case "回复信": case "审稿意见回复":
                case "回复审稿人": case "审稿人意见回复": return PackageRole.Response;
                default: return null;
            }
        }

        // Preserve case, punctuation and non-whitespace characters. Exact string
        // equality is decisive. The key exists only during this bounded audit.
        private static string VisibleTextKey(string text, CancellationToken token)
        {
            var result = new StringBuilder(text.Length);
            bool space = false;
            for (int i = 0; i < text.Length; ++i)
            {
                if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                if (char.IsWhiteSpace(text[i])) { space = result.Length != 0; continue; }
                if (space) { result.Append(' '); space = false; }
                result.Append(text[i]);
            }
            return result.ToString();
        }

        internal void AppendTo(List<PackageFinding> rows)
        {
            foreach (var rule in rules.OrderBy(pair => pair.Key))
            {
                var (min, max) = rule.Value;
                int count = files.Count(item => item.Role == rule.Key);
                read.TryGetValue(rule.Key, out int complete);
                string title = "交稿要求 · " + PackageAudit.RoleName(rule.Key);
                string detail = Describe(rule.Key, min, max) + $"。已选 {count} 份，完整读取 {complete} 份。";
                if (count < min || count > max)
                {
                    string action = count < min ? $"还缺 {min - count} 份，请添加文件或更改角色。" :
                        $"超出 {count - max} 份，请核对是否多选或角色有误。";
                    rows.Add(new PackageFinding("Review", title, detail + action));
                    // A missing caption file can otherwise produce dozens of derivative
                    // missing-legend warnings. Responses never supply figure legends.
                    if (count < min && rule.Key != PackageRole.Response) CanCompareAbsences = false;
                }
                else if (count != complete)
                    rows.Add(new PackageFinding("Unknown", title, detail + "请先处理未读完的文件，再确认材料是否齐备。"));
                else rows.Add(new PackageFinding("Info", title, detail + "仅核对份数，内容与角色仍需复核。"));
            }
            rows.AddRange(warnings);
        }
    }
}

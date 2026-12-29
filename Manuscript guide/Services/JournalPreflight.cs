using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Manuscript_guide.Services
{
    // Only constant labels, counts and positions may reach this object. In particular,
    // script diagnostics can contain user input, so retain the line, never the message.
    internal sealed class JournalPreflight
    {
        internal int FileVersion { get; private set; }
        internal string Compatibility { get; private set; }
        internal int DuplicateCount { get; private set; }
        internal int ConflictCount { get; private set; }
        internal int WarningCount { get; private set; }
        internal int ActiveRules { get; private set; }
        internal int Requirements { get; private set; }
        internal string Summary { get; private set; }
        internal string Details { get; private set; }

        internal static string Describe(JournalStandard journal) => Inspect(journal).Summary;

        internal static JournalPreflight Inspect(JournalStandard journal, int? fileVersion = null)
        {
            if (journal == null) throw new ArgumentNullException(nameof(journal));
            var result = new JournalPreflight();
            var copy = journal.Copy();
            copy.ClearRepairPermissions();
            result.Build(copy, fileVersion);
            return result;
        }

        private static string Place(JournalRule rule, int index) =>
            rule.ScriptLine > 0 ? "脚本第 " + rule.ScriptLine + " 行" : "手工第 " + (index + 1) + " 条";

        private void Build(JournalStandard copy, int? fileVersion)
        {
            bool hasSource = !string.IsNullOrEmpty(copy.RuleScript);
            FileVersion = fileVersion ?? JournalFile.PortableVersion(hasSource, copy.HasProvenance);
            var rules = copy.ForScan().Rules;
            var policy = copy.PolicyForSubmission();
            Requirements = policy.Entries.Count(item => item.Key != "checks");
            bool scope = policy.HasBodyScope, modern = policy.NeedsSubmission37, draftError = false;
            var notes = new List<string>();
            void Warn(string text)
            {
                WarningCount++;
                if (notes.Count < 12) notes.Add("• " + text);
            }

            if (hasSource && !copy.ScriptEnabled)
            {
                try
                {
                    var generated = JournalScriptCompiler.CompilePlan(copy.RuleScript, false, out var draft);
                    scope = draft.HasBodyScope;
                    modern = draft.NeedsSubmission37;
                    if (generated.Count + copy.Rules.Count > JournalStandards.RuleLimit)
                        Warn("启用脚本后规则总数会超过 " + JournalStandards.RuleLimit + " 条，请先精简。");
                    if (generated.Count == 0 && draft.Entries.Count == 0)
                        Warn("停用的脚本没有可执行规则或投稿要求，启用前请补充。");
                    else
                        Warn("脚本已停用。启用后可生成 " + generated.Count + " 条规则、" +
                            draft.Entries.Count(item => item.Key != "checks") + " 项要求，本次未执行。");
                }
                catch (InvalidDataException error)
                {
                    draftError = true;
                    string line = error.Data["ScriptLine"] is int at ? "第 " + at + " 行" : "";
                    Warn("停用的脚本" + line + "未通过编译，请在脚本编辑器核对。");
                }
            }
            // Compatibility is reported for the supported 3.x line. JSON v2 can
            // include newer directives, so the envelope alone is insufficient.
            Compatibility = draftError ? "待核实" : modern ? "3.7+" : copy.HasProvenance || scope ? "3.4+" : "3.0+";
            var seen = new Dictionary<string, int>(StringComparer.Ordinal);
            var words = new Dictionary<string, int>(StringComparer.Ordinal);
            var styles = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int i = 0; i < rules.Count; ++i)
            {
                var rule = rules[i];
                if (!rule.Enabled) continue;
                ActiveRules++;
                // Control characters are rejected by the journal validator; the prefix
                // also distinguishes literal/whole-word and case-sensitive matching.
                string key = (rule.WholeWord ? "W" : "P") + (rule.MatchCase ? "C" : "I") +
                    (rule.MatchCase ? rule.Source : rule.Source.ToUpperInvariant());
                string target = key + "\0" + rule.Replacement + "\0" +
                    (rule.Italic.HasValue ? rule.Italic.Value ? "i" : "r" : "");
                string Where(int previous) => Place(rules[previous], previous) + " 与 " + Place(rule, i);
                if (seen.TryGetValue(target, out int same))
                {
                    DuplicateCount++;
                    Warn(Where(same) + " 的匹配条件与建议相同，请核对是否需要保留两条。");
                    continue;
                }
                seen.Add(target, i);
                int conflict = -1;
                if (rule.Replacement.Length > 0)
                {
                    if (!words.TryGetValue(key, out int previous)) words.Add(key, i);
                    else if (rules[previous].Replacement != rule.Replacement) conflict = previous;
                }
                if (rule.Italic.HasValue)
                {
                    if (!styles.TryGetValue(key, out int previous)) styles.Add(key, i);
                    else if (rules[previous].Italic != rule.Italic) conflict = previous;
                }
                if (conflict >= 0)
                {
                    ConflictCount++;
                    Warn(Where(conflict) + " 的匹配条件相同，目标写法或正斜体不同，请复核。");
                }
            }
            if (ActiveRules + Requirements == 0 && copy.Formats.Count == 0)
                Warn("当前没有生效的规则、投稿要求或版式，请核对启用状态。");
            string status = !hasSource ? "无脚本" : copy.ScriptEnabled ? "脚本已启用" : "脚本已停用";
            Summary = (fileVersion.HasValue ? "文件格式 v" : "副本格式 v") + FileVersion + " · 3.x 兼容 " + Compatibility + " · " + status +
                (WarningCount > 0 ? " · " + WarningCount + " 项提示" : "");
            var lines = new List<string>
            {
                "生效规则 " + ActiveRules + " 条 · 投稿要求 " + Requirements + " 项 · 版式 " + copy.Formats.Count + " 套",
                "匹配与建议重复 " + DuplicateCount + " 条 · 同条件目标冲突 " + ConflictCount + " 条"
            };
            if (modern) lines.Add("材料份数、文章类型及研究条件需要 3.7 及以上版本。请按本次稿件确认适用性。");
            else if (scope || copy.HasProvenance) lines.Add("来源资料或篇幅范围指令需要 3.4 及以上版本。");
            lines.AddRange(notes);
            if (notes.Count < WarningCount) lines.Add("另有 " + (WarningCount - notes.Count) + " 项提示未逐条显示。");
            Details = string.Join(Environment.NewLine, lines);
        }
    }
}

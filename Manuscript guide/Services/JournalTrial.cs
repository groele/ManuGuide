using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // No clipboard, traces, undo state, file path, sample or profile is retained in the result.
    internal sealed class JournalTrialResult
    {
        internal string Summary { get; }
        internal string Details { get; }
        internal int ReviewCount { get; }
        internal int UnknownCount { get; }

        internal JournalTrialDelta Delta { get; }

        internal JournalTrialResult(string summary, string details, int reviews, int unknown, JournalTrialDelta delta = null)
        {
            Summary = summary;
            Details = details;
            ReviewCount = reviews;
            UnknownCount = unknown;
            Delta = delta;
        }
    }

    internal static class JournalTrial
    {
        internal const int MaxCharacters = 50000;
        private const int MaxRows = 20;
        private const int MaxDetails = 3000;

        private sealed class Evaluation
        {
            internal int Terms, Requirements, TermReviews, PolicyReviews, Unknown;
            internal JournalTrialDelta.Trace Trace;
            internal int Reviews => TermReviews + PolicyReviews;
            internal readonly List<string> Missing = new List<string>();
            internal readonly List<string> Pending = new List<string>();
            internal readonly List<string> Notes = new List<string>();

            internal void Add(SubmissionLevel level, string description, bool term = false)
            {
                if (level == SubmissionLevel.Unknown)
                {
                    ++Unknown;
                    if (Missing.Count < MaxRows) Missing.Add("未核验 · " + description);
                }
                else if (level == SubmissionLevel.Info)
                {
                    if (Notes.Count < MaxRows) Notes.Add("说明 · " + description);
                }
                else
                {
                    if (term) ++TermReviews;
                    else ++PolicyReviews;
                    if (Pending.Count < MaxRows) Pending.Add("待确认 · " + description);
                }
            }

            internal string Overview(string label) =>
                $"{label}　文字规则 {Terms} 条，投稿要求 {Requirements} 项。待确认 {Reviews} 项（用词 {TermReviews}，投稿 {PolicyReviews}），未核验 {Unknown} 项。";
        }

        // Match the plain-text package reader. Exported field instructions can contain entire
        // references, authors and annotations that must never be counted as manuscript text.
        internal static bool ContainsFieldCode(string text) => !string.IsNullOrEmpty(text) &&
            (text.IndexOfAny(new[] { '\0', '\u0013', '\u0014', '\u0015' }) >= 0 ||
             text.IndexOf("CSL_CITATION", StringComparison.OrdinalIgnoreCase) >= 0 ||
             text.IndexOf("CSL_BIBLIOGRAPHY", StringComparison.OrdinalIgnoreCase) >= 0 ||
             text.IndexOf("ADDIN EN.", StringComparison.OrdinalIgnoreCase) >= 0);

        internal static JournalTrialResult Run(JournalStandard current, JournalStandard candidate, string sample, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (candidate == null) throw new InvalidDataException("请先选择要试跑的期刊规范。");
            if (sample?.Length > MaxCharacters) throw new InvalidDataException("样稿最多 50000 个字符，请缩短后重试。");
            if (string.IsNullOrWhiteSpace(sample)) throw new InvalidDataException("请先粘贴要核对的样稿文字。");
            if (ContainsFieldCode(sample))
                throw new InvalidDataException("样稿包含域标记或控制符，请复制可见正文。");

            var next = Evaluate(candidate, sample, token, current != null);
            var output = new StringBuilder().AppendLine(next.Overview("副本"));
            JournalTrialDelta delta = null;
            if (current != null)
            {
                var prior = Evaluate(current, sample, token, true);
                delta = JournalTrialDelta.Compare(prior.Trace, next.Trace, token);
                output.AppendLine(prior.Overview("当前")).AppendLine(delta.Summary);
                if (delta.Context.Length > 0) output.AppendLine(delta.Context);
                for (int i = 0; i < next.Pending.Count; ++i)
                    next.Pending[i] = delta.Annotate(i, next.Pending[i]);
            }
            output.AppendLine("仅试跑已启用的文字规则和明确配置的投稿要求。按规则合并用词命中，跳过可识别的文献列表。");
            output.AppendLine("段号按换行计算，含空行。节选可能缺少章节和声明，请用完整稿件复核。").AppendLine();
            int shown = 0;
            foreach (string line in next.Missing.Concat(next.Pending).Concat(next.Notes))
            {
                token.ThrowIfCancellationRequested();
                if (shown == MaxRows || output.Length + line.Length > MaxDetails - 100) break;
                output.AppendLine(line);
                ++shown;
            }
            int total = next.Reviews + next.Unknown;
            if (shown < total) output.AppendLine($"另有 {total - shown} 项待确认或未核验，未逐项列出。");
            else if (total == 0) output.AppendLine("这段样稿未触发待办。未验证样稿以外的内容。");
            token.ThrowIfCancellationRequested();
            return new JournalTrialResult($"副本 · 待确认 {next.Reviews} 项 · 未核验 {next.Unknown} 项",
                output.ToString().TrimEnd(), next.Reviews, next.Unknown, delta);
        }

        private static Evaluation Evaluate(JournalStandard source, string text, CancellationToken token, bool compare)
        {
            token.ThrowIfCancellationRequested();
            var journal = source.Copy();
            JournalStandards.Validate(journal, false);
            journal.ClearRepairPermissions();
            var policy = journal.PolicyForSubmission();
            var result = new Evaluation { Trace = compare ? new JournalTrialDelta.Trace(policy) : null };
            // "checks configured" is a selector, not a test or a manuscript requirement.
            result.Requirements = policy.Entries.Count(entry => entry.Key != "checks");
            int styles = 0;
            var rules = journal.ForScan().Rules;
            foreach (var rule in rules)
            {
                token.ThrowIfCancellationRequested();
                if (!rule.Enabled) continue;
                if (rule.Italic.HasValue)
                {
                    ++styles;
                    if (rule.Replacement.Length == 0 || rule.MatchCase && rule.Source == rule.Replacement) continue;
                }
                ++result.Terms;
            }
            if (styles > 0)
            {
                result.Trace?.Unknown("format", "italic");
                result.Add(SubmissionLevel.Unknown, $"{styles} 条规则涉及正斜体，请在 Word 中核对字形。");
            }
            if (journal.Formats.Count > 0)
            {
                result.Trace?.Unknown("format", "layouts");
                result.Add(SubmissionLevel.Unknown, $"{journal.Formats.Count} 套版式需在 Word 中检查，粘贴文字不含排版信息。");
            }
            if (policy.FileRules.Count > 0)
            {
                result.Trace?.Unknown("package", "files");
                result.Add(SubmissionLevel.Unknown, $"本方案有 {policy.FileRules.Count} 项交稿文件要求，请在多文件核对中检查附件。");
            }
            if (result.Terms > 0)
            {
                var scanner = new PackageTerminology(journal, token);
                scanner.Inspect(text, "样稿", token);
                var rows = new List<PackageFinding>();
                var indexes = compare ? new Queue<int>() : null;
                if (compare) scanner.AppendWithReviewIndexes(rows, token, indexes.Enqueue);
                else scanner.AppendTo(rows, token);
                foreach (var row in rows)
                {
                    token.ThrowIfCancellationRequested();
                    // Only the export-safe fields. LocalHint can reveal both spellings.
                    if (row.Level == "Info") continue;
                    if (row.Level == "Review") result.Trace?.Term(rules[indexes.Dequeue()], row.Title);
                    else result.Trace?.Unknown("terms", "scope", true);
                    result.Add(row.Level == "Review" ? SubmissionLevel.Review : SubmissionLevel.Unknown,
                        row.Title + "　" + row.Detail, true);
                }
            }
            if (result.Requirements > 0) InspectPolicy(result, policy, text, token);
            if (result.Terms == 0 && result.Requirements == 0 && result.Unknown == 0)
            {
                result.Trace?.Unknown("trial", "empty");
                result.Add(SubmissionLevel.Unknown, "没有启用可试跑的文字规则或投稿要求。请核对规则开关。");
            }
            token.ThrowIfCancellationRequested();
            return result;
        }

        // A general submission scan also checks default declarations, privacy and draft markers.
        // Those would obscure what importing this particular profile would change.
        private static void InspectPolicy(Evaluation result, SubmissionPolicy policy, string text, CancellationToken token)
        {
            bool citations = policy.Entries.Any(entry => entry.Key == "citations");
            bool summary = policy.AbstractWords > 0 || policy.AbstractHan > 0 ||
                policy.KeywordsMin > 0 || policy.KeywordsMax > 0 || policy.RequireData ||
                policy.RequireInterests || policy.RequireContributions || policy.RequireFunding;
            foreach (var provider in SubmissionProviders.For(policy, false))
            {
                token.ThrowIfCancellationRequested();
                bool structure = provider.Id == "structure.summary";
                bool conditional = provider.Id == "declarations.conditional";
                if (!conditional && provider.Id != "structure.sections" && provider.Id != "length.body" &&
                    !(structure && summary) && !(citations && provider.Id.StartsWith("citations.", StringComparison.Ordinal)))
                    continue;
                List<SubmissionCheck> rows;
                try { rows = provider.Inspect(text, policy, token); }
                catch (RegexMatchTimeoutException) { rows = null; }
                if (rows == null || rows.Count == 0)
                {
                    result.Trace?.Unknown(provider.Id, "unavailable", true);
                    result.Add(SubmissionLevel.Unknown, provider.Name + "未能完成，请人工核对。");
                    continue;
                }
                foreach (var row in rows)
                {
                    token.ThrowIfCancellationRequested();
                    if (structure && !Configured(row.RuleId, policy)) continue;
                    // Section labels and targets can be arbitrary user text, even in otherwise valid profiles.
                    bool sections = provider.Disclosure == SubmissionDisclosure.SectionLabels;
                    string caption = sections ? row.RuleId == "section.required" ? $"必需章节 {row.Instance}" :
                        row.RuleId == "section.order" ? "章节顺序" : "章节范围" : row.Title;
                    result.Trace?.Policy(provider, policy, row, caption);
                    if (row.Level == SubmissionLevel.Info && row.RuleId != "length.estimate") continue;
                    string label;
                    if (sections) label = caption + "　" + row.BlindDetail;
                    else if (structure || conditional || provider.Id == "length.body")
                        label = caption + "　" + row.Detail;
                    else label = provider.Name + " · " + caption;
                    result.Add(row.Level, label);
                }
                if (structure && !rows.Any(row => row.RuleId == "summary.abstract" ||
                    row.RuleId == "summary.scope" && row.Level == SubmissionLevel.Unknown))
                {
                    if (policy.AbstractWords > 0 && !rows.Any(r => r.RuleId == "summary.abstract.words"))
                    {
                        result.Trace?.Unknown(provider.Id, "summary.abstract.words.1");
                        result.Add(SubmissionLevel.Unknown, "未识别独立英文摘要，未能核对英文词数上限。");
                    }
                    if (policy.AbstractHan > 0 && !rows.Any(r => r.RuleId == "summary.abstract.han"))
                    {
                        result.Trace?.Unknown(provider.Id, "summary.abstract.han.1");
                        result.Add(SubmissionLevel.Unknown, "未识别独立中文摘要，未能核对汉字数上限。");
                    }
                }
            }
        }

        private static bool Configured(string id, SubmissionPolicy policy)
        {
            switch (id)
            {
                case "summary.scope": return true;
                case "summary.abstract": return policy.AbstractWords > 0 || policy.AbstractHan > 0;
                case "summary.abstract.words": return policy.AbstractWords > 0;
                case "summary.abstract.han": return policy.AbstractHan > 0;
                case "summary.keywords": return policy.KeywordsMin > 0 || policy.KeywordsMax > 0;
                case "statement.data": return policy.RequireData;
                case "statement.interests": return policy.RequireInterests;
                case "statement.contributions": return policy.RequireContributions;
                case "statement.funding": return policy.RequireFunding;
                default: return false;
            }
        }
    }
}

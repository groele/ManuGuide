using System;
using System.Collections.Generic;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    public static class IssueMetadataService
    {
        public static List<IssueItem> EnrichAll(List<IssueItem> issues)
        {
            if (issues == null)
            {
                return new List<IssueItem>();
            }

            Action<IssueItem> reviewJournal = null;
            foreach (IssueItem issue in issues)
            {
                if (issue?.Type == "custom")
                {
                    if (reviewJournal == null) reviewJournal = JournalScanner.Reviewer();
                    reviewJournal(issue);
                }
                else Enrich(issue);
            }

            return issues;
        }

        public static IssueItem Enrich(IssueItem issue)
        {
            if (issue == null)
            {
                return null;
            }

            if (SelectionTextCleanup.Enrich(issue)) return issue;
            if (issue.Type == "custom")
            {
                JournalScanner.Reviewer()(issue);
                return issue;
            }

            if (string.IsNullOrEmpty(issue.RuleId))
            {
                issue.RuleId = DiagnosticRuleRegistry.ResolveRuleId(issue.Type, issue.Subtype);
            }

            DiagnosticRuleDefinition rule = DiagnosticRuleRegistry.FindByKey(issue.RuleId);
            issue.RuleTitle = rule == null ? issue.Subtype : rule.Title;
            issue.CanAutoFix = rule != null && rule.AutoFixPolicy == AutoFixPolicy.Safe;
            if ((issue.OriginalText?.Length ?? 0) > 512 || (issue.RecommendFix?.Length ?? 0) > 512)
            {
                issue.CanAutoFix = false;
                issue.AutoFixReason = "匹配内容过长，请手动核实，避免大范围改写。";
            }
            else if (rule == null || (!string.IsNullOrEmpty(issue.OriginalText) && issue.RecommendFix == null))
            {
                issue.CanAutoFix = false;
                issue.AutoFixReason = "未找到对应的修复规则或建议，请人工核实。";
            }
            else if (issue.Type == "sub" && issue.Subtype == "UnicodeSubscript" && !SettingsManager.Current.UseNativeSubscript)
            {
                issue.CanAutoFix = false;
                issue.AutoFixReason = "已选择保留 Unicode 角标，无需再次改写。";
            }
            else if (!issue.CanAutoFix)
            {
                issue.AutoFixReason = rule.AutoFixPolicy == AutoFixPolicy.ManualOnly
                    ? "该规则需要结合上下文人工判断，已禁止自动改写。"
                    : issue.CanConfirmInBatch ? "请在批量修复中核对上下文，勾选规则后再应用。"
                    : "该规则属于预览建议，批量修复不会自动应用。";
            }
            else
            {
                issue.AutoFixReason = null;
            }

            if (string.IsNullOrEmpty(issue.MatchReason))
            {
                issue.MatchReason = issue.Desc;
            }

            return issue;
        }
    }
}

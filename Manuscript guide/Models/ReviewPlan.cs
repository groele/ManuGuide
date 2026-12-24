using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using Manuscript_guide.Services;

namespace Manuscript_guide.Models
{
    internal enum ReviewFilter { All, Automatic, Manual, Fixed }

    // One read-only decision per view. Changing the search text cannot enlarge an
    // operation already in flight, or hide an overlapping automatic diagnosis.
    internal sealed class ReviewPlan
    {
        internal readonly List<IssueItem> Visible = new List<IssueItem>();
        internal readonly List<IssueItem> Changes = new List<IssueItem>();
        internal readonly HashSet<IssueItem> Conflicts = new HashSet<IssueItem>();
        internal int ManualCount { get; private set; }
        internal int ConflictCount { get; private set; }
        internal int PendingCount { get; private set; }
        internal bool Filtered { get; private set; }
        internal string RuleId { get; private set; }
        internal int AvailableCount { get; private set; }
        internal int AutomaticCount { get; private set; }
        internal int FixedCount { get; private set; }
        internal string Query { get; private set; }
        internal ReviewFilter Filter { get; private set; }

        internal static ReviewPlan Create(IEnumerable<IssueItem> source, string query, ReviewFilter filter, string ruleId = null)
        {
            var plan = new ReviewPlan { RuleId = ruleId, Query = (query ?? "").Trim(), Filter = filter };
            plan.Filtered = plan.Query.Length != 0 || filter != ReviewFilter.All || !string.IsNullOrEmpty(ruleId);
            var rows = source.Where(i => i != null && !i.IsIgnored).ToList();
            var candidates = rows.Where(IsCandidate)
                .OrderBy(i => i.Start).ThenBy(i => i.End).ToList();
            for (int a = 0; a < candidates.Count;)
            {
                int end = candidates[a].End, b = a + 1;
                while (b < candidates.Count && candidates[b].Start < end)
                    end = Math.Max(end, candidates[b++].End);
                if (b > a + 1)
                    for (int i = a; i < b; i++) plan.Conflicts.Add(candidates[i]);
                a = b;
            }
            foreach (var row in rows)
            {
                if (!row.IsFixed) plan.PendingCount++;
                if (!plan.Matches(row) || (!string.IsNullOrEmpty(ruleId) && row.RuleId != ruleId)) continue;
                bool conflict = plan.Conflicts.Contains(row);
                bool eligible = !conflict && IsCandidate(row);
                plan.AvailableCount++;
                if (row.IsFixed) plan.FixedCount++;
                else if (eligible) plan.AutomaticCount++;
                if (filter == ReviewFilter.Fixed && !row.IsFixed ||
                    filter == ReviewFilter.Automatic && !eligible ||
                    filter == ReviewFilter.Manual && (row.IsFixed || eligible)) continue;
                plan.Visible.Add(row);
                if (eligible) plan.Changes.Add(row);
                else if (!row.IsFixed)
                {
                    plan.ManualCount++;
                    if (conflict) plan.ConflictCount++;
                }
            }
            plan.Changes.Sort((a, b) => b.Start.CompareTo(a.Start));
            return plan;
        }

        private static bool IsCandidate(IssueItem i) => !i.IsFixed && i.CanAutoFix && i.Start >= 0 && i.End > i.Start &&
            !string.IsNullOrEmpty(i.OriginalText) && !string.IsNullOrEmpty(i.RecommendFix);

        private bool Matches(IssueItem i)
        {
            return Query.Length == 0 || Contains(i.OriginalText) || Contains(i.RecommendFix) ||
                Contains(i.RuleId) || Contains(i.RuleTitle) || Contains(i.Desc) || Contains(i.Type) ||
                Contains(i.AutoFixReason);
        }

        private bool Contains(string value) => value != null && value.IndexOf(Query, StringComparison.OrdinalIgnoreCase) >= 0;

        internal string ExportHtml(string module, string state)
        {
            var html = new StringBuilder();
            html.Append("<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">")
                .Append("<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">")
                .Append("<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'\">")
                .Append("<title>ManuCheck 校对清单</title><style>")
                .Append("body{font:15px/1.65 'Segoe UI','Microsoft YaHei',sans-serif;color:#203349;margin:4% auto;width:92%;max-width:1160px}")
                .Append("h1{font-size:25px;margin:0}p,small{color:#495f77}table{width:100%;border-collapse:collapse;table-layout:fixed}")
                .Append("th,td{text-align:left;padding:10px;border-bottom:1px solid #d9e1ea;vertical-align:top;overflow-wrap:anywhere}")
                .Append("th{background:#eaf3fb}td{white-space:pre-wrap}th:first-child{width:10%}th:last-child{width:31%}tr{break-inside:avoid}")
                .Append("</style></head><body><h1>ManuCheck 校对清单</h1><p>")
                .Append(WebUtility.HtmlEncode(module)).Append(" · ").Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm"))
                .Append(" · ").Append(WebUtility.HtmlEncode(state)).Append("</p><p>")
                .Append(new[] { "全部建议", "可批量修复", "需人工确认", "已修复" }[(int)Filter]);
            if (!string.IsNullOrEmpty(RuleId)) html.Append(" · 规则 ").Append(WebUtility.HtmlEncode(RuleId));
            if (Query.Length > 0) html.Append(" · 关键词「").Append(WebUtility.HtmlEncode(Query)).Append("」");
            html.Append(" · 显示 ").Append(Visible.Count).Append(" 项 · 可批量修复 ").Append(Changes.Count)
                .Append(" 项 · 人工确认 ").Append(ManualCount).Append(" 项</p>")
                .Append("<table><thead><tr><th>状态</th><th>规则</th><th>扫描原文</th><th>建议</th><th>说明</th></tr></thead><tbody>");
            var selectable = new HashSet<IssueItem>(Changes);
            foreach (var issue in Visible)
            {
                string status = issue.IsFixed ? "已修复" : selectable.Contains(issue) ? "可修复" :
                    Conflicts.Contains(issue) ? "重叠待核" : "人工确认";
                html.Append("<tr>");
                foreach (var value in new[] { status, issue.RuleTitle ?? issue.RuleId, issue.OriginalText })
                    html.Append("<td>").Append(WebUtility.HtmlEncode(value ?? "")).Append("</td>");
                html.Append("<td>");
                foreach (var run in SubscriptFormatter.PreviewRuns(issue))
                {
                    string tag = run.Position < 0 ? "sub" : run.Position > 0 ? "sup" : null;
                    if (tag != null) html.Append("<").Append(tag).Append(">");
                    html.Append(WebUtility.HtmlEncode(run.Text));
                    if (tag != null) html.Append("</").Append(tag).Append(">");
                }
                string note = string.Join("\n", new[] { issue.Desc, issue.AutoFixReason }.Where(x => !string.IsNullOrWhiteSpace(x)));
                html.Append("</td><td>").Append(WebUtility.HtmlEncode(note)).Append("</td></tr>");
            }
            return html.Append("</tbody></table><p>清单记录扫描时的原文和本次操作状态。请在 Word 中核对当前正文与格式。</p></body></html>").ToString();
        }
    }
}

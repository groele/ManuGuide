using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using Manuscript_guide.Services;

namespace Manuscript_guide.Models
{
    internal enum ReviewFilter { All, Automatic, Manual, Fixed }

    // Half-open offsets in Word's main story, relative to Content.Start.
    internal sealed class ReviewScope
    {
        internal int Start { get; }
        internal int End { get; }
        internal ReviewScope(int start, int end)
        {
            if (start < 0 || end <= start) throw new ArgumentOutOfRangeException(nameof(end));
            Start = start;
            End = end;
        }
        internal bool Contains(IssueItem item) => item != null &&
            item.Start >= Start && item.End <= End && item.End > item.Start;
    }

    // One read-only decision per view. Changing the search text cannot enlarge an
    // operation already in flight, or hide an overlapping automatic diagnosis.
    internal sealed class ReviewPlan
    {
        internal readonly List<IssueItem> Visible = new List<IssueItem>();
        internal readonly List<IssueItem> Confirmable = new List<IssueItem>();
        internal readonly List<IssueItem> Changes = new List<IssueItem>();
        internal HashSet<IssueItem> Conflicts { get; private set; }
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

        internal ReviewScope Scope { get; private set; }
        internal bool DocumentOrder { get; private set; }
        internal int ScopeCount { get; private set; }

        // Geometry, eligibility and overlap do not change when the user types a
        // query or switches tabs. Validate them cheaply before reusing the index.
        internal sealed class Index
        {
            internal readonly IssueItem[] Rows;
            internal readonly int[] Order;
            internal readonly HashSet<IssueItem> Conflicts = new HashSet<IssueItem>();
            private readonly Position[] positions;

            private struct Position
            {
                internal int Start, End;
                internal bool Ignored, Candidate, Heading, TitleUnknown;
            }

            internal Index(IEnumerable<IssueItem> source)
            {
                Rows = source.ToArray();
                positions = new Position[Rows.Length];
                for (int i = 0; i < Rows.Length; ++i)
                {
                    var item = Rows[i];
                    if (item == null) continue;
                    positions[i] = new Position { Start = item.Start, End = item.End,
                        Ignored = item.IsIgnored, Candidate = BlocksOverlap(item),
                        Heading = item.IsHeading, TitleUnknown = item.TitleUnknown };
                }
                Order = Enumerable.Range(0, Rows.Length)
                    .Where(i => Rows[i] != null && !positions[i].Ignored)
                    .OrderBy(i => positions[i].Start).ThenBy(i => positions[i].End).ToArray();

                int previous = -1, end = -1;
                foreach (int i in Order)
                {
                    if (!positions[i].Candidate) continue;
                    if (previous >= 0 && positions[i].Start < end)
                    {
                        // Every member of a connected overlap group is unsafe.
                        Conflicts.Add(Rows[previous]);
                        Conflicts.Add(Rows[i]);
                    }
                    previous = i;
                    end = Math.Max(end, positions[i].End);
                }
            }

            internal bool Matches(IList<IssueItem> source)
            {
                if (source.Count != Rows.Length) return false;
                for (int i = 0; i < Rows.Length; i++)
                {
                    var row = Rows[i];
                    if (!ReferenceEquals(row, source[i])) return false;
                    if (row == null) continue;
                    var saved = positions[i];
                    if (row.Start != saved.Start || row.End != saved.End || row.IsHeading != saved.Heading ||
                        row.TitleUnknown != saved.TitleUnknown ||
                        row.IsIgnored != saved.Ignored || BlocksOverlap(row) != saved.Candidate) return false;
                }
                return true;
            }
        }

        internal static ReviewPlan Create(IEnumerable<IssueItem> source, string query, ReviewFilter filter, string ruleId = null,
            ReviewScope scope = null, bool documentOrder = false) =>
            FromIndex(new Index(source), query, filter, ruleId, scope, documentOrder);

        internal static ReviewPlan FromIndex(Index index, string query, ReviewFilter filter, string ruleId = null,
            ReviewScope scope = null, bool documentOrder = false)
        {
            var plan = new ReviewPlan { Scope = scope, DocumentOrder = documentOrder, RuleId = ruleId,
                Query = (query ?? "").Trim(), Filter = filter, Conflicts = index.Conflicts };
            plan.Filtered = plan.Query.Length != 0 || filter != ReviewFilter.All || !string.IsNullOrEmpty(ruleId);
            bool[] changes = null;
            int count = documentOrder ? index.Order.Length : index.Rows.Length;
            for (int n = 0; n < count; n++)
            {
                int position = documentOrder ? index.Order[n] : n;
                var row = index.Rows[position];
                if (row == null || row.IsIgnored) continue;
                // Cross-boundary conflicts are found above, before any view filtering.
                if (scope != null && !scope.Contains(row)) continue;
                plan.ScopeCount++;
                if (!row.IsFixed) plan.PendingCount++;
                if ((!string.IsNullOrEmpty(ruleId) && row.RuleId != ruleId) || !plan.Matches(row)) continue;
                bool conflict = plan.Conflicts.Contains(row);
                bool eligible = !conflict && !row.TitleUnknown && !row.IsHeading && IsCandidate(row);
                plan.AvailableCount++;
                if (row.IsFixed) plan.FixedCount++;
                else if (eligible) plan.AutomaticCount++;
                if (filter == ReviewFilter.Fixed && !row.IsFixed ||
                    filter == ReviewFilter.Automatic && !eligible ||
                    filter == ReviewFilter.Manual && (row.IsFixed || eligible)) continue;
                plan.Visible.Add(row);
                if (eligible)
                {
                    if (changes == null) changes = new bool[index.Rows.Length];
                    changes[position] = true;
                }
                else if (!row.IsFixed)
                {
                    if (!conflict && !row.TitleUnknown && (row.CanConfirmInBatch || row.IsHeading && IsCandidate(row)))
                        plan.Confirmable.Add(row);
                    plan.ManualCount++;
                    if (conflict) plan.ConflictCount++;
                }
            }
            if (changes != null)
                for (int n = index.Order.Length - 1; n >= 0; n--)
                {
                    int position = index.Order[n];
                    if (changes[position]) plan.Changes.Add(index.Rows[position]);
                }
            return plan;
        }

        // Only narrow the frozen, conflict-checked list. Rebuilding an index from
        // selected rules would lose overlaps with unselected or hidden rows.
        internal List<IssueItem> ChangesForRules(ISet<string> ruleIds)
        {
            if (ruleIds == null) throw new ArgumentNullException(nameof(ruleIds));
            return Changes.FindAll(item => ruleIds.Contains(item.RuleId));
        }

        private static bool BlocksOverlap(IssueItem i) =>
            IsCandidate(i) || i.CanConfirmInBatch || (i.JournalConflict && !i.IsFixed && i.Start >= 0 && i.End > i.Start);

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
            if (Scope != null) html.Append(" · 仅选区（Word 正文位置 ").Append(Scope.Start).Append("–").Append(Scope.End).Append("）");
            if (DocumentOrder) html.Append(" · 按原文顺序");
            if (!string.IsNullOrEmpty(RuleId)) html.Append(" · 规则 ").Append(WebUtility.HtmlEncode(RuleId));
            if (Query.Length > 0) html.Append(" · 关键词「").Append(WebUtility.HtmlEncode(Query)).Append("」");
            if (Visible.Any(x => x.Type == "cleanup")) html.Append(" · 空格清理中，· 表示普通空格，⍽ 表示不间断空格");
            html.Append(" · 显示 ").Append(Visible.Count).Append(" 项 · 可批量修复 ").Append(Changes.Count)
                .Append(" 项 · 人工确认 ").Append(ManualCount).Append(" 项</p>")
                .Append("<table><thead><tr><th>状态</th><th>规则</th><th>扫描原文</th><th>建议</th><th>说明</th></tr></thead><tbody>");
            var selectable = new HashSet<IssueItem>(Changes);
            foreach (var issue in Visible)
            {
                string status = issue.IsFixed ? "已修复" : selectable.Contains(issue) ? "可修复" :
                    Conflicts.Contains(issue) ? "重叠待核" : "人工确认";
                html.Append("<tr>");
                foreach (var value in new[] { status, issue.RuleTitle ?? issue.RuleId, issue.ShowSpacing(issue.OriginalText, Scope == null) })
                    html.Append("<td>").Append(WebUtility.HtmlEncode(value ?? "")).Append("</td>");
                html.Append("<td>");
                bool omitDefinition = Scope != null && issue.Subtype == "DefinitionLag";
                if (omitDefinition || issue.Type == "consistency" || issue.IsJournalNote) html.Append("请人工核对");
                else foreach (var run in SubscriptFormatter.PreviewRuns(issue))
                {
                    string tag = run.Position < 0 ? "sub" : run.Position > 0 ? "sup" : null;
                    if (tag != null) html.Append("<").Append(tag).Append(">");
                    html.Append(WebUtility.HtmlEncode(issue.ShowSpacing(run.Text, Scope == null)));
                    if (tag != null) html.Append("</").Append(tag).Append(">");
                }
                if (issue.JournalItalic.HasValue) html.Append(issue.JournalItalic.Value ? "（斜体）" : "（正体）");
                string note = omitDefinition ? "缩写首次使用早于全称定义，请在原文核对。" : string.Join("\n", new[] { issue.Desc, issue.AutoFixReason }.Where(x => !string.IsNullOrWhiteSpace(x)));
                html.Append("</td><td>").Append(WebUtility.HtmlEncode(note)).Append("</td></tr>");
            }
            return html.Append("</tbody></table><p>清单记录扫描时的原文和本次操作状态。请在 Word 中核对当前正文与格式。</p></body></html>").ToString();
        }
    }
}

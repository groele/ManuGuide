using System;
using System.Collections.Generic;
using System.Linq;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    // Display in reading order, commit in the original descending order. Never
    // reconstruct a plan from the checked rows: a hidden overlap still counts.
    internal sealed class BatchPreview
    {
        internal sealed class Entry
        {
            internal readonly IssueItem Issue;
            internal readonly string Reason;
            private readonly string id, rule, type, subtype, stamp, original, replacement, context, title;
            private readonly int start, end;
            private readonly bool? italic;
            private readonly bool done, ignored, automatic, heading, titleUnknown, conflict;

            internal Entry(IssueItem item, string reason)
            {
                Issue = item;
                Reason = reason;
                id = item.IssueId;
                rule = item.RuleId;
                type = item.Type;
                subtype = item.Subtype;
                stamp = item.JournalRuleStamp;
                context = item.Context;
                title = item.RuleTitle;
                start = item.Start;
                end = item.End;
                original = item.OriginalText;
                replacement = item.RecommendFix;
                italic = item.JournalItalic;
                done = item.IsFixed;
                ignored = item.IsIgnored;
                automatic = item.CanAutoFix;
                heading = item.IsHeading;
                titleUnknown = item.TitleUnknown;
                conflict = item.JournalConflict;
            }

            internal bool Unchanged => Issue.IssueId == id && Issue.RuleId == rule && Issue.Type == type &&
                Issue.Subtype == subtype && Issue.JournalRuleStamp == stamp && Issue.JournalItalic == italic &&
                Issue.Start == start && Issue.End == end && Issue.Context == context && Issue.RuleTitle == title &&
                Issue.OriginalText == original && Issue.RecommendFix == replacement && Issue.IsFixed == done &&
                Issue.IsIgnored == ignored && Issue.CanAutoFix == automatic && Issue.IsHeading == heading &&
                Issue.TitleUnknown == titleUnknown && Issue.JournalConflict == conflict;

            public string Rule => title ?? rule ?? subtype;
            public string Position => (heading ? "标题 · " : "") + Range(start, end);
            public string Excerpt => heading || Issue.CanConfirmInBatch ? context : null;
            public string Before => Visible(original);
            public string After => string.IsNullOrEmpty(replacement) ? "无替换建议" :
                Visible(replacement) + (italic.HasValue ? (italic.Value ? "（斜体）" : "（正体）") :
                type == "sub" ? "（角标）" : type != "ital" ? "" :
                subtype == "LatinUpright" || subtype == "MathFunctionUpright" ? "（正体）" : "（斜体）");

            private string Visible(string value)
            {
                if (string.IsNullOrEmpty(value)) return "（空）";
                if (type == "cleanup") value = value.Replace(" ", "·");
                return value.Replace("\u00a0", "⍽").Replace("\t", "→").Replace("\r", "¶").Replace("\n", "↵");
            }
        }

        private readonly ReviewPlan review;
        private readonly DocumentSnapshot snapshot;
        private readonly string snapshotId;
        private readonly IssueItem[] originalOrder, confirmedCandidates;
        private readonly HashSet<IssueItem> requiresConfirmation;
        private readonly bool interactive;
        internal bool RequiresConfirmation(IssueItem issue) => requiresConfirmation.Contains(issue);
        internal readonly Entry[] Rows;
        internal readonly IssueItem[] Changes;

        // ReviewScope and issue ranges are zero-based, half-open main-story
        // offsets. Show the first and last character, numbered from one.
        internal static string Range(int start, int end) => start < 0 || start >= end ? "范围失效" :
            end == start + 1 ? $"正文第 {end} 位" : $"正文第 {start + 1}–{end} 位";

        internal BatchPreview(ReviewPlan plan, DocumentSnapshot source, bool interactive = false)
        {
            review = plan;
            this.interactive = interactive;
            snapshot = source;
            snapshotId = source?.SnapshotId;
            originalOrder = plan.Changes.ToArray();
            confirmedCandidates = plan.Confirmable.ToArray();
            requiresConfirmation = interactive && source?.IsComplete == true && source.ProtectedRanges != null &&
                (source.Features & SnapshotFeatures.ProtectedRanges) != 0
                ? new HashSet<IssueItem>(confirmedCandidates) : new HashSet<IssueItem>();
            var allowed = new HashSet<IssueItem>(originalOrder);
            allowed.UnionWith(requiresConfirmation);
            Action<IssueItem> journal = null;
            var rows = new List<Entry>(plan.Visible.Count);
            foreach (var item in plan.Visible)
            {
                string reason = item.IsFixed ? "已修复" :
                    item.TitleUnknown ? "无法核实标题位置，请单独核对。" :
                    plan.Conflicts.Contains(item) ? "与其他建议重叠，请逐条核对。" :
                    source?.ProtectedRanges != null && item.Start >= 0 && item.End > item.Start &&
                        item.End <= int.MaxValue - source.ContentStart &&
                        source.ProtectedRanges.Intersects(source.ContentStart + item.Start, source.ContentStart + item.End)
                        ? "位于保护区域，保留原文。" :
                    item.IsHeading && !RequiresConfirmation(item) ? "标题不自动修改，请单独核对。" :
                    !allowed.Contains(item) ? item.AutoFixReason ?? "需人工确认。" :
                    Validate(item, ref journal);
                if (reason != null) allowed.Remove(item);
                rows.Add(new Entry(item, reason));
            }
            Rows = rows.OrderBy(row => row.Issue.Start).ThenBy(row => row.Issue.End).ToArray();
            Changes = requiresConfirmation.Count == 0 ? originalOrder.Where(allowed.Contains).ToArray()
                : allowed.OrderByDescending(i => i.Start).ThenByDescending(i => i.End).ToArray();
        }

        private string Validate(IssueItem item, ref Action<IssueItem> journal)
        {
            bool confirm = RequiresConfirmation(item) && !item.CanAutoFix;
            if (item.IsIgnored || item.IsFixed || item.TitleUnknown || item.JournalConflict ||
                (item.IsHeading && !RequiresConfirmation(item)) ||
                !(confirm ? item.CanConfirmInBatch : item.CanAutoFix) ||
                string.IsNullOrWhiteSpace(item.RuleId) ||
                item.Start < 0 || item.End <= item.Start || item.OriginalText?.Length != item.End - item.Start ||
                string.IsNullOrEmpty(item.RecommendFix) || (review.Scope != null && !review.Scope.Contains(item)))
                return "范围或建议已失效，请重新扫描。";
            if (snapshot != null)
            {
                if (!snapshot.IsComplete || snapshot.FullText == null || item.End > snapshot.FullText.Length ||
                    snapshot.ContentStart < 0 || item.End > int.MaxValue - snapshot.ContentStart ||
                    string.CompareOrdinal(snapshot.FullText, item.Start, item.OriginalText, 0, item.OriginalText.Length) != 0)
                    return "原文与扫描结果不一致，请重新扫描。";
                if (snapshot.ProtectedRanges == null || (snapshot.Features & SnapshotFeatures.ProtectedRanges) == 0 ||
                    snapshot.ProtectedRanges.Intersects(snapshot.ContentStart + item.Start, snapshot.ContentStart + item.End))
                    return "位于保护区域，保留原文。";
            }

            // Recheck mutable settings and the complete journal rule stamp on a
            // detached copy. Opening the preview must never change review rows.
            var copy = new IssueItem
            {
                Start = item.Start, End = item.End, OriginalText = item.OriginalText, RecommendFix = item.RecommendFix,
                Type = item.Type, Subtype = item.Subtype, RuleId = item.RuleId, RuleTitle = item.RuleTitle,
                JournalRuleStamp = item.JournalRuleStamp, JournalItalic = item.JournalItalic, Context = item.Context
            };
            if (item.Type == "custom")
            {
                if (journal == null) journal = JournalScanner.Reviewer();
                journal(copy);
            }
            else
            {
                var rule = DiagnosticRuleRegistry.FindByKey(item.RuleId);
                if (rule != null && !SettingsManager.IsRuleEnabled(rule.ModuleType, rule.RuleId))
                    return "该规则已停用，请重新扫描。";
                IssueMetadataService.Enrich(copy);
            }
            if (confirm)
                return DiagnosticRuleRegistry.FindByKey(copy.RuleId)?.AutoFixPolicy == AutoFixPolicy.PreviewOnly &&
                    copy.CanConfirmInBatch ? null : "建议已变化，请重新核对。";
            return copy.CanAutoFix && copy.RuleId == item.RuleId ? null : copy.AutoFixReason ?? "规则已变化，请重新扫描。";
        }

        internal bool IsCurrent(ReviewPlan plan, DocumentSnapshot source, Entry toggled = null)
        {
            if (!ReferenceEquals(review, plan) || !ReferenceEquals(snapshot, source) || snapshotId != source?.SnapshotId)
                return false;
            Action<IssueItem> journal = null;
            // A single preview toggle never writes. Check that one entry now;
            // a repair always revalidates every row, both before and after backup.
            if (toggled != null)
                return toggled.Unchanged && toggled.Reason == null && !plan.Conflicts.Contains(toggled.Issue) &&
                    Validate(toggled.Issue, ref journal) == null;
            if (!originalOrder.SequenceEqual(plan.Changes) || !confirmedCandidates.SequenceEqual(plan.Confirmable) ||
                plan.Visible.Count != Rows.Length ||
                Rows.Any(r => !r.Unchanged)) return false;
            foreach (var item in Changes)
                if (plan.Conflicts.Contains(item) || Validate(item, ref journal) != null) return false;
            return true;
        }

        // A rule identifier alone never grants permission for a review-only
        // suggestion or title. Explicit UI grants are exact scan-row identities.
        internal List<IssueItem> Select(ISet<string> rules, ISet<IssueItem> omitted = null) =>
            Changes.Where(i => !RequiresConfirmation(i) && !i.IsHeading && !i.TitleUnknown &&
                (rules == null || rules.Contains(i.RuleId)) && omitted?.Contains(i) != true).ToList();

        internal List<IssueItem> SelectApproved(ISet<IssueItem> approved) =>
            Changes.Where(i => interactive && !i.TitleUnknown && approved?.Contains(i) == true).ToList();
    }
}

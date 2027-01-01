using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void InvalidateChangedProtection()
        {
            scanComplete = false;
            currentSnapshot = null;
            currentSnapshotDocument = null;
            currentProtectionRanges.Clear();
            hasCurrentProtectionSnapshot = false;
            lastSingleEdit = null;
            ProtectedRangeService.InvalidateCache();
            UpdatePendingCount();
            txtFooterStatus.Text = ProtectionChanged;
            ShowToast(ProtectionChanged);
        }

        private void UndoIssue_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            Word.Document doc = GetActiveDocument();
            if (doc == null) { ShowToast("未找到活动文档，请重新打开文档并扫描。"); return; }

            try
            {
                if (!IsResultForDocument(doc))
                {
                    ShowNotice("该撤销记录属于另一份文档。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);
                string moduleType = issue != null ? issue.Type : currentModuleType;
                if (!ScopeAllowsAction(doc, issue)) return;
                int undoDelta = 0;
                if (selectionSession != null)
                {
                    string name = CorrectionTracker.CreateBookmarkName(issueId, moduleType);
                    if (!doc.Bookmarks.Exists(name) || !InsideLiveScope(doc.Bookmarks[name].Range))
                    {
                        ShowToast("当前撤销位置超出选区，请重新检查。");
                        return;
                    }
                    var anchor = doc.Bookmarks[name].Range;
                    undoDelta = (issue.OriginalText ?? "").Length - (anchor.End - anchor.Start);
                }
                if (!WordWriteGuard.TryValidateDocument(doc, out var invalid)) { ShowToast(invalid); return; }
                bool protectionPrevalidated = false;
                if (lastSingleEdit != null && !lastSingleEdit.Matches(doc))
                {
                    scanComplete = false;
                    hasCurrentProtectionSnapshot = false;
                    lastSingleEdit = null;
                }
                if (hasCurrentProtectionSnapshot)
                {
                    string bookmarkName = CorrectionTracker.CreateBookmarkName(issueId, moduleType);
                    if (!doc.Bookmarks.Exists(bookmarkName))
                    {
                        ShowNotice("撤销定位书签已失效，请重新扫描。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                        return;
                    }

                    Word.Range undoRange = doc.Bookmarks[bookmarkName].Range;
                    if (ProtectedRangeService.IntersectsAnyRange(
                        currentProtectionRanges,
                        undoRange.Start,
                        undoRange.End))
                    {
                        ShowNotice("目标位置目前属于受保护区域，已停止撤销。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                        return;
                    }
                    protectionPrevalidated = true;
                }

                bool success;
                using (protectionPrevalidated && lastSingleEdit != null
                    ? WordWriteGuard.UseProtection(doc, currentProtectionRanges) : null)
                    success = CorrectionTracker.Instance.ExecuteUndo(doc, issueId, moduleType, protectionPrevalidated);
                if (success)
                {
                    if (issue != null)
                    {
                        int oldEnd = issue.End;
                        int originalLength = (issue.OriginalText ?? string.Empty).Length;
                        int delta = originalLength - (issue.End - issue.Start);
                        if (selectionSession == null || scanComplete)
                        {
                            AdjustIssueOffsetsAfterMutation(issue, originalLength, delta);
                            AdjustProtectedRangesAfterMutation(oldEnd, delta);
                        }
                        RecordScopeEdit(doc, undoDelta, scanComplete);
                        issue.IsFixed = false;
                    }

                    DocumentStateManager.InvalidateDocument(doc);
                    if (scanComplete && issue != null && WordWriteGuard.NeedsProtectionRefresh(doc,
                        currentResultContentStart + issue.Start, issue.RecommendFix, issue.OriginalText))
                    {
                        InvalidateChangedProtection();
                        return;
                    }
                    if (scanComplete) lastSingleEdit = selectionSession?.Body ?? new BodyCheckpoint(doc);
                    UpdatePendingCount();
                    ShowToast("已撤销此次改写。");
                }
                else
                {
                    ShowToast("目标已更改或书签已失效，未能安全撤销。请核对正文。");
                }
            }
            catch (Exception ex)
            {
                ShowNotice("撤销失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private bool EnsureIssueBookmark(Word.Document doc, IssueItem issue)
        {
            string bookmarkName = CorrectionTracker.CreateBookmarkName(issue.IssueId, issue.Type);
            if (doc.Bookmarks.Exists(bookmarkName))
            {
                Word.Range anchored = doc.Bookmarks[bookmarkName].Range;
                return InsideLiveScope(anchored) &&
                    WordWriteGuard.TryValidateTarget(doc, anchored, currentResultContentStart + issue.Start, issue.OriginalText, out _);
            }

            if (currentSnapshot != null && IsSnapshotForDocument(doc))
            {
                using (DocumentScanContext.Begin(doc, currentSnapshot))
                {
                    return EnsureIssueBookmarkWithinCurrentContext(doc, issue);
                }
            }

            if (hasCurrentProtectionSnapshot && IsResultForDocument(doc))
            {
                Word.Range range = DocumentScanContext.CreateRangeFromTextSpan(
                    doc,
                    issue.Start,
                    issue.End - issue.Start,
                    issue.OriginalText);
                if (range == null || !InsideLiveScope(range) || ProtectedRangeService.IntersectsAnyRange(
                    currentProtectionRanges, range.Start, range.End))
                {
                    return false;
                }

                return !string.IsNullOrEmpty(CorrectionTracker.Instance.CreateBookmark(
                    doc,
                    issue.IssueId,
                    range,
                    issue.Type,
                    true));
            }

            return EnsureIssueBookmarkWithinCurrentContext(doc, issue);
        }

        private bool EnsureIssueBookmarkWithinCurrentContext(Word.Document doc, IssueItem issue)
        {
            Word.Range range = DocumentScanContext.CreateRangeFromTextSpan(
                doc,
                issue.Start,
                issue.End - issue.Start,
                issue.OriginalText);
            if (range == null || !InsideLiveScope(range))
            {
                return false;
            }

            return !string.IsNullOrEmpty(CorrectionTracker.Instance.CreateBookmark(
                doc,
                issue.IssueId,
                range,
                issue.Type));
        }

        private void AdjustIssueOffsetsAfterMutation(IssueItem changedIssue, int newLength, int delta)
        {
            int originalEnd = changedIssue.End;
            changedIssue.End = changedIssue.Start + newLength;
            HashSet<IssueItem> invalidated = null;
            foreach (IssueItem issue in currentIssues)
            {
                if (ReferenceEquals(issue, changedIssue))
                {
                    continue;
                }

                // A manually ignored row may be restored later. Its anchor must
                // still follow preceding edits, even when the same token repeats.
                if (issue.Start >= originalEnd)
                {
                    issue.Start += delta;
                    issue.End += delta;
                }
                else if (!issue.IsFixed && issue.End > changedIssue.Start)
                {
                    // An overlapping diagnosis was based on text that has just
                    // changed and is no longer safe to apply automatically.
                    if (issue.IsIgnored && ignoredSuggestions.Count != 0)
                    {
                        if (invalidated == null) invalidated = new HashSet<IssueItem>();
                        invalidated.Add(issue);
                    }
                    issue.IsIgnored = true;
                }
            }

            if (invalidated == null) return;
            // Discard stale entries without changing the remaining undo order.
            var history = ignoredSuggestions.ToArray();
            ignoredSuggestions.Clear();
            for (int i = history.Length - 1; i >= 0; i--)
                if (!invalidated.Contains(history[i])) ignoredSuggestions.Push(history[i]);
        }

        private void AdjustProtectedRangesAfterMutation(int originalTextEnd, int delta)
        {
            if (!hasCurrentProtectionSnapshot || delta == 0)
            {
                return;
            }

            int documentPivot = currentResultContentStart + originalTextEnd;
            foreach (ProtectedTextRange range in currentProtectionRanges)
            {
                if (range.Start >= documentPivot)
                {
                    range.Start += delta;
                    range.End += delta;
                }
                else if (range.End > documentPivot)
                {
                    // A validated correction should never overlap a protected
                    // range. Discard the cheap snapshot if Word reports one.
                    currentProtectionRanges.Clear();
                    hasCurrentProtectionSnapshot = false;
                    return;
                }
            }
        }
    }
}

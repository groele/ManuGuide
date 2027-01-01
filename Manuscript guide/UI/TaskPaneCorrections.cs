using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;
using Manuscript_guide.Services;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void AcceptIssue_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            var issue = currentIssues.Find(x => x.IssueId == issueId);
            if (issue?.CanConfirmInBatch == true)
            {
                if (OfferBatchRefresh || CanPreviewBatch) OpenBatch_Click(sender, e);
                else ShowToast("请先重新检查当前范围。");
                return;
            }
            AcceptIssue(issue, advanceOption.IsChecked);
        }

        private void AcceptIssue(IssueItem issue, bool advance)
        {
            var before = displayedReview;
            if (!IsIdle || issue == null || issue.IsFixed || issue.IsIgnored ||
                before == null || !before.Visible.Contains(issue)) return;
            string issueId = issue.IssueId;
            if (!scanComplete || scanTruncated)
            {
                ShowToast("检查不完整，请先缩小范围并重新扫描。");
                return;
            }

            Word.Document doc = GetActiveDocument();
            if (doc == null) { ShowToast("未找到活动文档，请重新打开文档并扫描。"); return; }

            try
            {
                if (!IsResultForDocument(doc))
                {
                    ShowNotice("该问题属于另一份文档，请在当前文档重新扫描。", "需要重新扫描", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                if (!ScopeAllowsAction(doc, issue)) return;
                IssueMetadataService.Enrich(issue);
                if (!issue.CanAutoFix)
                {
                    if (issue.Type == "consistency" || issue.IsJournalNote) { JumpToIssue(issue); return; }
                    ShowNotice(issue.AutoFixReason + "\n\n请点击问题卡片定位后，在正文中人工修改。", "需要人工确认", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                if (!WordWriteGuard.TryValidateDocument(doc, out var invalid)) { ShowToast(invalid); return; }
                string snapshotReason = "当前结果不再对应此文档";
                bool current = currentSnapshot != null
                    ? IsSnapshotForDocument(doc) && DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out snapshotReason)
                    : lastSingleEdit != null && lastSingleEdit.Matches(doc);
                if (!current)
                {
                    DocumentStateManager.InvalidateDocument(doc);
                    currentSnapshot = null;
                    currentSnapshotDocument = null;
                    scanComplete = false;
                    RefreshReview();
                    ShowNotice(
                        "扫描后文档已经变化（" + snapshotReason + "），为避免修改错误位置，请重新扫描。",
                        "需要重新扫描",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                    return;
                }

                bool success;
                var undo = doc.Application.UndoRecord;
                bool startedUndo = false;
                if (!undo.IsRecordingCustomRecord)
                {
                    undo.StartCustomRecord("ManuCheck 应用修改");
                    startedUndo = true;
                }
                try
                {
                    using (hasCurrentProtectionSnapshot ? WordWriteGuard.UseProtection(doc, currentProtectionRanges) : null)
                    {
                        success = EnsureIssueBookmark(doc, issue) &&
                            CorrectionTracker.Instance.ExecuteCorrection(doc, issueId, issue.Type, issue.RecommendFix,
                                CorrectionActionResolver.Resolve(issue, doc), true);
                    }
                }
                finally
                {
                    if (startedUndo) undo.EndCustomRecord();
                }
                if (!success)
                {
                    ShowNotice("未能安全应用修改。请核对定位、原文和混合格式，重新扫描或手工处理。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                issue.IsFixed = true;
                int oldEnd = issue.End;
                int newLength = (issue.RecommendFix ?? string.Empty).Length;
                int delta = newLength - (issue.End - issue.Start);
                AdjustIssueOffsetsAfterMutation(issue, newLength, delta);
                AdjustProtectedRangesAfterMutation(oldEnd, delta);
                DocumentStateManager.InvalidateDocument(doc);
                currentSnapshot = null;
                currentSnapshotDocument = null;
                RecordScopeEdit(doc, delta, true);
                if (WordWriteGuard.NeedsProtectionRefresh(doc, currentResultContentStart + issue.Start,
                    issue.OriginalText, issue.RecommendFix))
                {
                    InvalidateChangedProtection();
                    return;
                }
                lastSingleEdit = selectionSession?.Body ?? new BodyCheckpoint(doc);
                UpdatePendingCount();
                if (advance) FocusPending(before, issue);
                else ShowToast("已应用修改。");
            }
            catch (Exception ex)
            {
                ShowNotice("应用修改失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void IgnoreIssue_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            IgnoreIssue(currentIssues.Find(x => x.IssueId == issueId), advanceOption.IsChecked);
        }

        private void IgnoreForManuscript_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);
            if (issue == null || issue.IsFixed || issue.IsIgnored) return;

            Word.Document doc;
            try { doc = GetActiveDocument(); }
            catch { doc = null; }
            if (doc == null) { ShowToast("未找到活动文档，请重新打开文档并扫描。"); return; }
            if (!IsResultForDocument(doc))
            {
                ShowNotice("该问题属于另一份文档，请重新扫描当前文档。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            string docPath;
            try { docPath = doc.FullName; }
            catch { docPath = null; }
            if (!ManuscriptIgnoreStore.CanPersistForPath(docPath))
            {
                ShowToast("请先保存稿件，再使用本稿忽略。");
                return;
            }

            try
            {
                bool added = ManuscriptIgnoreStore.Add(docPath, issue, activeIgnoreRecoveryDir);
                activeIgnoreDocPath = docPath;
                foreach (var candidate in currentIssues)
                {
                    if (candidate != null && !candidate.IsFixed && !candidate.IsIgnored &&
                        string.Equals(candidate.RuleId ?? string.Empty, issue.RuleId ?? string.Empty, StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(candidate.OriginalText ?? string.Empty, issue.OriginalText ?? string.Empty, StringComparison.Ordinal))
                    {
                        candidate.IsIgnored = true;
                    }
                }
                manuscriptIgnoreEntryCount = ManuscriptIgnoreStore.Load(docPath, activeIgnoreRecoveryDir).Count;
                if (panelManuscriptIgnoredDrawer.Visibility == Visibility.Visible)
                    RenderManuscriptIgnoredDrawer(docPath);
                UpdatePendingCount();
                ShowToast(added ? "已加入本稿忽略清单，后续扫描不再提示。" : "该词条已在本稿忽略清单中。");
            }
            catch (Exception ex)
            {
                ShowToast("保存本稿忽略清单失败：" + ex.Message);
            }
        }

        private void IgnoreIssue(IssueItem issue, bool advance)
        {
            var before = displayedReview;
            if (!IsIdle || issue == null || issue.IsIgnored || issue.IsFixed ||
                before == null || !before.Visible.Contains(issue)) return;
            string issueId = issue.IssueId;
            Word.Document doc = GetActiveDocument();
            if (doc == null) { ShowToast("未找到活动文档，请重新打开文档并扫描。"); return; }
            if (!IsResultForDocument(doc))
            {
                ShowNotice("该问题属于另一份文档，请重新扫描当前文档。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            bool retained = false;
            try
            {
                if (!ScopeAllowsAction(doc, issue)) return;
                string bookmarkName = CorrectionTracker.CreateBookmarkName(issueId, issue.Type);
                if (doc.Bookmarks.Exists(bookmarkName))
                {
                    Word.Range r = doc.Bookmarks[bookmarkName].Range;
                    bool matches = currentSnapshot != null
                        ? IsSnapshotForDocument(doc) && DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out _)
                        : lastSingleEdit != null && lastSingleEdit.Matches(doc);
                    using (matches && hasCurrentProtectionSnapshot ? WordWriteGuard.UseProtection(doc, currentProtectionRanges) : null)
                        retained = !matches || !InsideLiveScope(r) || !ShadingManager.TryClearIssueBookmark(
                            doc, bookmarkName, issue.Type, currentResultContentStart + issue.Start, issue.OriginalText, r);
                }
            }
            catch (Exception)
            {
                retained = true;
            }

            issue.IsIgnored = true;
            ignoredSuggestions.Push(issue);
            UpdatePendingCount();
            if (advance) FocusPending(before, issue);
            if (retained) ShowToast("已忽略建议。无法核实标记归属，已保留正文标记。");
        }

        private const string ProtectionChanged = "修改可能改变参考文献或公式范围，已停止继续修改。请重新扫描。";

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

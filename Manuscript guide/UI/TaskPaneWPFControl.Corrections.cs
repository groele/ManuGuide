using System;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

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
    }
}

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
        private async void FixAllModule_Click(object sender, RoutedEventArgs e)
        {
            await FixCurrentIssuesAsync(false);
        }

        private void ChooseBatch_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || !btnChooseBatch.IsEnabled) return;
            ShowPanel("repairs");
            repairScroll.ScrollToTop();
        }

        private async void ApplyBatchRules_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || panelRepairs.Visibility != Visibility.Visible || !btnFixAllModule.IsEnabled) return;
            var plan = displayedReview;
            var selected = batchPicker.SelectedRules(plan);
            if (selected.Count == 0) return;
            ShowReviewPanel();
            if (ReferenceEquals(plan, displayedReview)) await FixCurrentIssuesAsync(false, selected);
        }

        internal async Task FixCurrentIssuesAsync(bool isFullFix, ISet<string> selectedRules = null)
        {
            if (!IsIdle || currentIssues == null || currentIssues.Count == 0) return;
            if (!scanComplete || scanTruncated)
            {
                ShowToast("检测未完成或结果已截断，请缩小检测范围后再批量修复。");
                return;
            }

            Word.Document doc = GetActiveDocument();
            if (doc == null) { ShowToast("未找到活动文档，请重新打开文档并扫描。"); return; }
            if (!IsResultForDocument(doc) || currentSnapshot == null || !IsSnapshotForDocument(doc))
            {
                ShowNotice("当前问题快照已失效，请重新扫描后再执行批量修复。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            if (!WordWriteGuard.TryValidateDocument(doc, out var invalid))
            {
                ShowToast(invalid);
                return;
            }
            // Freeze the displayed selection before yielding to the backup operation.
            var plan = displayedReview;
            if (plan == null) return;
            var sortedIssues = selectedRules == null ? plan.Changes : plan.ChangesForRules(selectedRules);
            if (sortedIssues.Count == 0)
            {
                ShowToast("当前列表没有可批量修复的建议。请逐条确认剩余项目。");
                return;
            }

            if (selectionSession != null && !selectionSession.Matches(doc))
            {
                ShowToast(StaleScope);
                return;
            }
            if (!DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out string snapshotReason))
            {
                DocumentStateManager.InvalidateDocument(doc);
                currentSnapshot = null;
                currentSnapshotDocument = null;
                scanComplete = false;
                RefreshReview();
                ShowNotice(
                    "当前问题快照已经失效（" + snapshotReason + "），为避免错位修改，请重新扫描后再执行批量修复。",
                    "需要重新扫描",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            OperationCoordinator.Lease operation = null;

            try
            {
                operation = await BeginOperationAsync(doc, OperationKind.Repair);
                CancellationToken cancellationToken = operation.Token;
                progressAudit.Value = 0;
                string backupPath = null;
                if (SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix"))
                {
                    txtFooterStatus.Text = "正在建立并校验修复前备份…";
                    await YieldToWordUiAsync(cancellationToken);
                    try
                    {
                        EnsureOperationDocumentIsActive(doc, cancellationToken);
                        backupPath = await DocumentBackupService.CreateAsync(doc, cancellationToken);
                        EnsureOperationDocumentIsActive(doc, cancellationToken);
                        RememberBackup(doc, backupPath);
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception backupError)
                    {
                        txtFooterStatus.Text = "批量修复已停止：无法建立可靠备份。";
                        ShowNotice(
                            "执行批量修复前无法建立可靠备份：" + backupError.Message + "\n\n尚未执行批量修改。请检查可用空间和写入权限，或在 Word 中另存本地 .docx 副本，打开副本后重新扫描。",
                            "批量修复已停止",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                        return;
                    }
                }

                // Saving before backup can update fields or document text.
                // Revalidate after the backup boundary and before the first write.
                if (!DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out string postBackupReason))
                {
                    DocumentStateManager.InvalidateDocument(doc);
                    currentSnapshot = null;
                    currentSnapshotDocument = null;
                    scanComplete = false;
                    RefreshReview();
                    ShowNotice(
                        "建立备份后文档状态发生变化（" + postBackupReason + "），批量修复已停止，请重新扫描。",
                        "需要重新扫描",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                    return;
                }

                if (selectionSession != null && !selectionSession.Matches(doc))
                    throw new InvalidOperationException(StaleScope);
                int fixedCount = 0;
                int failedCount = 0;
                int skippedCount = 0;
                int manualCount = plan.ManualCount;
                BodyCheckpoint bodyAtYield = null;
                const int batchSize = 8;
                int batchEnd = 0;
                bool refreshProtection = false;
                using (DocumentScanContext.Begin(doc, currentSnapshot))
                {
                    for (int batchStart = 0; batchStart < sortedIssues.Count; batchStart = batchEnd)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        EnsureOperationDocumentIsActive(doc, cancellationToken);
                        if (!WordWriteGuard.TryValidateDocument(doc, out var beforeWrite))
                            throw new InvalidOperationException(beforeWrite);
                        if (bodyAtYield != null && (!bodyAtYield.Matches(doc) ||
                            (selectionSession != null && !selectionSession.AnchorMatches(currentResultContentStart))))
                            throw new InvalidOperationException("分批修复期间正文被其他操作改动，已保留完成的批次。");
                        int beforeBatch = fixedCount, scopedDelta = 0;
                        int limit = Math.Min(batchStart + batchSize, sortedIssues.Count);
                        var slice = System.Diagnostics.Stopwatch.StartNew();
                        RunWithWordUiPaused(() =>
                        {
                            if (!TryStartUndoRecord("ManuCheck 批量修复"))
                                throw new InvalidOperationException("Word 正在执行其他撤销操作或无法建立撤销记录。");
                            try
                            {
                                for (int i = batchStart; i < limit; i++)
                                {
                                    cancellationToken.ThrowIfCancellationRequested();
                                    if (i > batchStart && slice.ElapsedMilliseconds >= 32) break;
                                    batchEnd = i + 1;
                                    IssueItem issue = sortedIssues[i];
                                    IssueMetadataService.Enrich(issue);
                                    if (!issue.CanAutoFix)
                                    {
                                        manualCount++;
                                        continue;
                                    }
                                    if (issue.IsFixed || issue.IsIgnored || CorrectionTracker.Instance.CanUndo(doc, issue.IssueId))
                                    {
                                        skippedCount++;
                                        continue;
                                    }

                                    try
                                    {
                                        if (!EnsureIssueBookmarkWithinCurrentContext(doc, issue))
                                        {
                                            skippedCount++;
                                            continue;
                                        }
                                        Action<Word.Range> customFormatAction = CorrectionActionResolver.Resolve(issue, doc);
                                        if (CorrectionTracker.Instance.ExecuteCorrection(
                                            doc, issue.IssueId, issue.Type, issue.RecommendFix, customFormatAction, true))
                                        {
                                            issue.IsFixed = true;
                                            fixedCount++;
                                            if (selectionSession != null)
                                                scopedDelta += issue.RecommendFix.Length - (issue.End - issue.Start);
                                            refreshProtection = WordWriteGuard.NeedsProtectionRefresh(doc,
                                                currentResultContentStart + issue.Start, issue.OriginalText, issue.RecommendFix);
                                            if (refreshProtection) break;
                                        }
                                        else
                                        {
                                            failedCount++;
                                        }
                                    }
                                    catch
                                    {
                                        failedCount++;
                                    }
                                }
                            }
                            finally
                            {
                                EndUndoRecord();
                                if (selectionSession != null && fixedCount != beforeBatch)
                                {
                                    RecordScopeEdit(doc, scopedDelta, false);
                                    if (selectionSession.Body == null) throw new InvalidOperationException(StaleScope);
                                }
                            }
                        });

                        if (refreshProtection) break;
                        txtFooterStatus.Text = $"正在分批修复... ({Math.Min(batchEnd, sortedIssues.Count)}/{sortedIssues.Count})";
                        progressAudit.Value = 100.0 * batchEnd / sortedIssues.Count;
                        if (batchEnd < sortedIssues.Count)
                        {
                            bodyAtYield = selectionSession?.Body ?? new BodyCheckpoint(doc);
                            await YieldToWordUiAsync(cancellationToken);
                        }
                    }
                }

                currentSnapshot = null;
                currentSnapshotDocument = null;
                currentProtectionRanges.Clear();
                hasCurrentProtectionSnapshot = false;
                scanComplete = false;
                if (fixedCount > 0)
                {
                    DocumentStateManager.InvalidateDocument(doc);
                }
                if (refreshProtection)
                {
                    InvalidateChangedProtection();
                    txtFooterStatus.Text = $"已修复 {fixedCount} 处。" + ProtectionChanged;
                    return;
                }
                UpdatePendingCount();
                string scope = plan.Scope != null ? "选区" : plan.Filtered ? "筛选项" : isFullFix || currentModuleType == "all" ? "全部专项" : "本模块";
                if (selectedRules != null) scope += $"所选 {selectedRules.Count} 条规则";
                txtFooterStatus.Text = $"{scope}批量修复完成：成功 {fixedCount}，人工确认 {manualCount}（含重叠 {plan.ConflictCount}），跳过 {skippedCount}，失败 {failedCount}。" +
                    (selectedRules == null ? "" : $" 未选 {plan.Changes.Count - sortedIssues.Count} 处。") +
                    (string.IsNullOrEmpty(backupPath) ? string.Empty : " 备份已保存。");
                ShowToast($"{scope}已修复 {fixedCount} 处，失败 {failedCount} 处。");
            }
            catch (OperationCanceledException)
            {
                DocumentStateManager.InvalidateDocument(doc);
                if (operation?.CanReport != true) return;
                currentSnapshot = null;
                currentSnapshotDocument = null;
                hasCurrentProtectionSnapshot = false;
                scanComplete = false;
                if (IsResultForDocument(doc)) RefreshReview();
                txtFooterStatus.Text = "批量修复已取消，已完成的批次保留。请重新扫描后继续。";
            }
            catch (Exception ex)
            {
                DocumentStateManager.InvalidateDocument(doc);
                if (operation?.CanReport != true) return;
                currentSnapshot = null;
                currentSnapshotDocument = null;
                hasCurrentProtectionSnapshot = false;
                scanComplete = false;
                if (IsResultForDocument(doc)) RefreshReview();
                txtFooterStatus.Text = "批量修复已停止，请重新扫描。" + ex.Message;
            }
            finally
            {
                EndOperation(operation);
            }
        }
    }
}

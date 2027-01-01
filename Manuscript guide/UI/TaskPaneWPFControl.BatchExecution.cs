using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private sealed class BatchExecutionCounts
        {
            internal int Fixed;
            internal int Failed;
            internal int Skipped;
            internal int Manual;
            internal readonly int InitialManual;
            internal bool RefreshProtection;

            internal BatchExecutionCounts(int initialManual)
            {
                InitialManual = initialManual;
                Manual = initialManual;
            }
        }

        internal async Task FixCurrentIssuesAsync(bool isFullFix, ISet<string> selectedRules = null,
            BatchPreview preview = null, ISet<IssueItem> approved = null)
        {
            if (!IsIdle || currentIssues == null || currentIssues.Count == 0) return;
            if (preview == null && ReturnToBatchPreview()) return;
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
            var batch = preview ?? new BatchPreview(plan, currentSnapshot);
            bool CurrentBatch() => ReferenceEquals(plan, displayedReview) && reviewIndex?.Matches(currentIssues) == true &&
                (preview == null ? batch.IsCurrent(plan, currentSnapshot) :
                    ReferenceEquals(preview, batchPicker.Preview) && approved?.Count > 0 &&
                    batchPicker.Approved(plan, currentSnapshot).SetEquals(approved));
            if (!CurrentBatch())
            {
                ShowToast("预览、方案或期刊已变化，请重新扫描后核对。");
                return;
            }
            var sortedIssues = preview == null ? batch.Select(selectedRules) : batch.SelectApproved(approved);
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
            if (!EnsureSnapshotStillCurrent(doc, "当前问题快照已经失效（{0}），为避免错位修改，请重新扫描后再执行批量修复。"))
                return;

            OperationCoordinator.Lease operation = null;
            var counts = new BatchExecutionCounts(plan.ManualCount + plan.Changes.Count - batch.Changes.Length);
            bool hasJournalRules = sortedIssues.Exists(i => i.Type == "custom");
            string journalId = SettingsManager.Current.ActiveJournalId;

            void ReportInterrupted(string reason)
            {
                // Only count outcomes that reached the end of their write attempt.
                int skipped = counts.Skipped + counts.Manual - counts.InitialManual;
                int completed = counts.Fixed + skipped + counts.Failed;
                progressAudit.Value = 100.0 * completed / sortedIssues.Count;
                string details = $"已修复 {counts.Fixed} 处，未处理 {sortedIssues.Count - completed} 处。" +
                    (skipped == 0 ? "" : $"跳过 {skipped} 处。") + (counts.Failed == 0 ? "" : $"失败 {counts.Failed} 处。");
                txtFooterStatus.Text = reason + details + (counts.Fixed > 0 ? "已完成的修改保留。" : "") + "请重新扫描。";
                ShowToast(details);
            }

            try
            {
                operation = await BeginOperationAsync(doc, OperationKind.Repair);
                CancellationToken cancellationToken = operation.Token;
                progressAudit.Value = 0;

                string backupPath = await TryCreateBatchRecoveryPointAsync(doc, cancellationToken);
                if (backupPath == BatchBackupFailed) return;

                if (!EnsureSnapshotStillCurrent(doc, "建立备份后文档状态发生变化（{0}），批量修复已停止，请重新扫描。"))
                    return;
                if (!CurrentBatch())
                    throw new InvalidOperationException("预览、方案或期刊已变化，尚未写入任何修改。");
                if (selectionSession != null && !selectionSession.Matches(doc))
                    throw new InvalidOperationException(StaleScope);

                WordTitleProtection.Validate(doc, currentSnapshot, sortedIssues);
                await RunBatchWriteLoopAsync(doc, sortedIssues, batch, preview, approved,
                    hasJournalRules, journalId, counts, cancellationToken);

                InvalidateAfterBatch(doc, counts.Fixed);
                if (counts.RefreshProtection)
                {
                    InvalidateChangedProtection();
                    ReportInterrupted("修改可能改变参考文献或公式范围，已停止继续修改。");
                    return;
                }
                UpdatePendingCount();
                string summary = BuildBatchCompletionMessage(plan, batch, sortedIssues.Count,
                    isFullFix, selectedRules, preview, counts, backupPath, out string scope);
                txtFooterStatus.Text = summary;
                ShowToast($"{scope}已修复 {counts.Fixed} 处，失败 {counts.Failed} 处。");
            }
            catch (OperationCanceledException)
            {
                HandleBatchAbort(doc, operation);
                if (operation?.CanReport == true) ReportInterrupted("批量修复已取消。");
            }
            catch (Exception ex)
            {
                HandleBatchAbort(doc, operation);
                if (operation?.CanReport == true) ReportInterrupted("批量修复已停止。" + ex.Message);
            }
            finally
            {
                EndOperation(operation);
            }
        }

        private const string BatchBackupFailed = "\0FAILED";

        private bool EnsureSnapshotStillCurrent(Word.Document doc, string messageFormat)
        {
            if (DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out string reason))
                return true;
            DocumentStateManager.InvalidateDocument(doc);
            currentSnapshot = null;
            currentSnapshotDocument = null;
            scanComplete = false;
            RefreshReview();
            ShowNotice(string.Format(messageFormat, reason), "需要重新扫描",
                MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }

        private async Task<string> TryCreateBatchRecoveryPointAsync(Word.Document doc, CancellationToken cancellationToken)
        {
            if (!SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix"))
                return null;
            txtFooterStatus.Text = "正在建立并校验恢复点。按 Esc 可取消。";
            await YieldToWordUiAsync(cancellationToken);
            try
            {
                EnsureOperationDocumentIsActive(doc, cancellationToken);
                await CreateOperationPointAsync(doc, BackupOperation.Repair, cancellationToken);
                return lastBackupFile;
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
                return BatchBackupFailed;
            }
        }

        private async Task RunBatchWriteLoopAsync(
            Word.Document doc,
            List<IssueItem> sortedIssues,
            BatchPreview batch,
            BatchPreview preview,
            ISet<IssueItem> approved,
            bool hasJournalRules,
            string journalId,
            BatchExecutionCounts counts,
            CancellationToken cancellationToken)
        {
            BodyCheckpoint bodyAtYield = null;
            const int batchSize = 8;
            int batchEnd = 0;

            using (DocumentScanContext.Begin(doc, currentSnapshot))
            {
                for (int batchStart = 0; batchStart < sortedIssues.Count; batchStart = batchEnd)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    EnsureOperationDocumentIsActive(doc, cancellationToken);
                    if (hasJournalRules && SettingsManager.Current.ActiveJournalId != journalId)
                        throw new InvalidOperationException("当前期刊已切换。");
                    if (!WordWriteGuard.TryValidateDocument(doc, out var beforeWrite))
                        throw new InvalidOperationException(beforeWrite);
                    if (bodyAtYield != null && (!bodyAtYield.Matches(doc) ||
                        (selectionSession != null && !selectionSession.AnchorMatches(currentResultContentStart))))
                        throw new InvalidOperationException("分批修复期间正文被其他操作改动，已保留完成的批次。");

                    int limit = Math.Min(batchStart + batchSize, sortedIssues.Count);
                    if (bodyAtYield != null)
                        WordTitleProtection.Validate(doc, currentSnapshot,
                            sortedIssues.GetRange(batchStart, limit - batchStart));

                    batchEnd = ProcessBatchSlice(doc, sortedIssues, batchStart, limit,
                        batch, preview, approved, counts, cancellationToken);
                    if (counts.RefreshProtection) break;

                    txtFooterStatus.Text = $"已处理 {batchEnd} / {sortedIssues.Count} 处，已修复 {counts.Fixed} 处。按 Esc 可取消。";
                    progressAudit.Value = 100.0 * batchEnd / sortedIssues.Count;
                    if (batchEnd < sortedIssues.Count)
                    {
                        bodyAtYield = selectionSession?.Body ?? new BodyCheckpoint(doc);
                        await YieldToWordUiAsync(cancellationToken);
                    }
                }
            }
        }

        private int ProcessBatchSlice(
            Word.Document doc,
            List<IssueItem> sortedIssues,
            int batchStart,
            int limit,
            BatchPreview batch,
            BatchPreview preview,
            ISet<IssueItem> approved,
            BatchExecutionCounts counts,
            CancellationToken cancellationToken)
        {
            int beforeBatch = counts.Fixed, scopedDelta = 0, batchEnd = batchStart;
            Action<IssueItem> checkJournal = null;
            var slice = Stopwatch.StartNew();
            RunWithWordUiPaused(() =>
            {
                // Hold the same COM record until this slice (text, bookmarks and shading) completes.
                var undo = doc.Application.UndoRecord;
                if (undo.IsRecordingCustomRecord)
                    throw new InvalidOperationException("Word 正在执行其他撤销操作，请稍后再试。");
                undo.StartCustomRecord("ManuCheck 批量修复");
                try
                {
                    for (int i = batchStart; i < limit; i++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (i > batchStart && slice.ElapsedMilliseconds >= 32) break;
                        batchEnd = i + 1;
                        scopedDelta += TryApplySingleBatchIssue(
                            doc, sortedIssues[i], batch, preview, approved, ref checkJournal, counts);
                        if (counts.RefreshProtection) break;
                    }
                }
                finally
                {
                    undo.EndCustomRecord();
                    if (selectionSession != null && counts.Fixed != beforeBatch)
                    {
                        RecordScopeEdit(doc, scopedDelta, false);
                        if (selectionSession.Body == null) throw new InvalidOperationException(StaleScope);
                    }
                }
            });
            return batchEnd;
        }

        private int TryApplySingleBatchIssue(
            Word.Document doc,
            IssueItem issue,
            BatchPreview batch,
            BatchPreview preview,
            ISet<IssueItem> approved,
            ref Action<IssueItem> checkJournal,
            BatchExecutionCounts counts)
        {
            if (issue.Type == "custom")
            {
                if (checkJournal == null) checkJournal = JournalScanner.Reviewer();
                checkJournal(issue);
            }
            else IssueMetadataService.Enrich(issue);

            var definition = DiagnosticRuleRegistry.FindByKey(issue.RuleId);
            bool enabled = definition == null ||
                SettingsManager.IsRuleEnabled(definition.ModuleType, definition.RuleId);
            bool confirmed = preview != null && approved.Contains(issue) &&
                batch.RequiresConfirmation(issue);
            bool safe = issue.CanAutoFix && (!issue.IsHeading || confirmed);
            if (issue.TitleUnknown || !enabled || !safe && !(confirmed && issue.CanConfirmInBatch &&
                definition?.AutoFixPolicy == AutoFixPolicy.PreviewOnly))
            {
                counts.Manual++;
                return 0;
            }
            if (issue.IsFixed || issue.IsIgnored || CorrectionTracker.Instance.CanUndo(doc, issue.IssueId))
            {
                counts.Skipped++;
                return 0;
            }

            try
            {
                if (!EnsureIssueBookmarkWithinCurrentContext(doc, issue))
                {
                    counts.Skipped++;
                    return 0;
                }
                Action<Word.Range> customFormatAction = CorrectionActionResolver.Resolve(issue, doc);
                if (CorrectionTracker.Instance.ExecuteCorrection(
                    doc, issue.IssueId, issue.Type, issue.RecommendFix, customFormatAction, true))
                {
                    issue.IsFixed = true;
                    counts.Fixed++;
                    int delta = selectionSession != null ? issue.RecommendFix.Length - (issue.End - issue.Start) : 0;
                    counts.RefreshProtection = WordWriteGuard.NeedsProtectionRefresh(doc,
                        currentResultContentStart + issue.Start, issue.OriginalText, issue.RecommendFix);
                    return delta;
                }
                counts.Failed++;
                return 0;
            }
            catch (OperationCanceledException) { throw; }
            catch
            {
                if (issue.IsFixed) throw;
                counts.Failed++;
                return 0;
            }
        }

        private void InvalidateAfterBatch(Word.Document doc, int fixedCount)
        {
            currentSnapshot = null;
            currentSnapshotDocument = null;
            currentProtectionRanges.Clear();
            hasCurrentProtectionSnapshot = false;
            scanComplete = false;
            if (fixedCount > 0) DocumentStateManager.InvalidateDocument(doc);
        }

        private void HandleBatchAbort(Word.Document doc, OperationCoordinator.Lease operation)
        {
            DocumentStateManager.InvalidateDocument(doc);
            if (operation?.CanReport != true) return;
            currentSnapshot = null;
            currentSnapshotDocument = null;
            hasCurrentProtectionSnapshot = false;
            scanComplete = false;
            if (IsResultForDocument(doc)) RefreshReview();
        }

        private string BuildBatchCompletionMessage(
            ReviewPlan plan,
            BatchPreview batch,
            int selectedCount,
            bool isFullFix,
            ISet<string> selectedRules,
            BatchPreview preview,
            BatchExecutionCounts counts,
            string backupPath,
            out string scope)
        {
            scope = plan.Scope != null ? "选区" : plan.Filtered ? "筛选项" : isFullFix || currentModuleType == "all" ? "全部专项" : "本模块";
            if (selectedRules != null) scope += $"所选 {selectedRules.Count} 条规则";
            else if (preview != null) scope += "所选项";
            return $"{scope}批量修复完成：成功 {counts.Fixed}，人工确认 {counts.Manual}（含重叠 {plan.ConflictCount}），跳过 {counts.Skipped}，失败 {counts.Failed}。" +
                (selectedRules == null && preview == null ? "" : $" 未选 {batch.Changes.Length - selectedCount} 处。") +
                (string.IsNullOrEmpty(backupPath) ? string.Empty : " 备份已保存。");
        }
    }
}

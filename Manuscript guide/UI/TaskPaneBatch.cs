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
        private async void OpenBatch_Click(object sender, RoutedEventArgs e) => await OpenBatchPreviewAsync();

        private async Task OpenBatchPreviewAsync()
        {
            if (!IsIdle || !IsCurrentWindow) return;
            if (OfferBatchRefresh)
            {
                await PrepareBatchAsync();
                return;
            }
            if (!CanPreviewBatch || ReturnToBatchPreview()) return;
            ShowPanel("repairs");
            repairScroll.ScrollToTop();
        }

        // Deliberately stop at the new preview. A previous snapshot, ignored
        // item or rule choice is never authorization to write a refreshed row.
        internal async Task PrepareBatchAsync()
        {
            if (!IsIdle || !IsCurrentWindow) return;
            bool refresh = displayedReview != null;
            if (refresh && !NeedsBatchRefresh) return;
            if (refresh && !IsResultForDocument(GetActiveDocument()))
            {
                ShowToast("稿件已切换，请在当前稿件中重新检测。");
                return;
            }
            if (!refresh && selectionSession != null)
            {
                ShowToast(StaleScope);
                return;
            }
            ShowPanel("repairs");
            repairScroll.ScrollToTop();
            bool complete = await RunScanCoreAsync(refresh ? currentModuleType : "all", refresh,
                refresh ? selectionSession : null, refreshMarkers: false);
            if (!complete || !IsCurrentWindow || !IsIdle || !CanPreviewBatch) return;
            RefreshRepairPage();
            repairScroll.ScrollToTop();
        }

        // A ribbon command must not discard a narrower draft, even if another
        // Word pane is active. Only the preview's own button confirms its rows.
        private bool ReturnToBatchPreview()
        {
            if (!IsCurrentWindow || !batchPicker.HasPendingScope(displayedReview, currentSnapshot))
                return false;
            Visibility = Visibility.Visible;
            if (!CanPreviewBatch)
            {
                ShowReviewPanel();
                ShowToast("当前筛选中没有可预览的建议。请调整筛选后核对已保留的选择。");
                return true;
            }
            ShowPanel("repairs");
            batchPicker.RevealPendingScope();
            ShowToast("已保留你的勾选和跳过项。请核对预览后点击「修复所选项」。");
            return true;
        }

        private async void ApplyBatchRules_Click(object sender, RoutedEventArgs e) => await ApplySelectedBatchAsync();

        internal async Task ApplySelectedBatchAsync()
        {
            if (!IsIdle || !CanPreviewBatch || panelRepairs.Visibility != Visibility.Visible) return;
            var plan = displayedReview;
            var approved = batchPicker.Approved(plan, currentSnapshot);
            if (approved.Count == 0) return;
            var preview = batchPicker.Preview;
            ShowReviewPanel();
            if (ReferenceEquals(plan, displayedReview)) await FixCurrentIssuesAsync(false, preview: preview, approved: approved);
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
            int fixedCount = 0, failedCount = 0, skippedCount = 0;
            int initialManual = plan.ManualCount + plan.Changes.Count - batch.Changes.Length;
            int manualCount = initialManual;
            bool hasJournalRules = sortedIssues.Exists(i => i.Type == "custom");
            string journalId = SettingsManager.Current.ActiveJournalId;
            void ReportInterrupted(string reason)
            {
                // Only count outcomes that reached the end of their write attempt.
                // The loop cursor may already point at the next item on cancellation.
                int skipped = skippedCount + manualCount - initialManual;
                int completed = fixedCount + skipped + failedCount;
                progressAudit.Value = 100.0 * completed / sortedIssues.Count;
                string details = $"已修复 {fixedCount} 处，未处理 {sortedIssues.Count - completed} 处。" +
                    (skipped == 0 ? "" : $"跳过 {skipped} 处。") + (failedCount == 0 ? "" : $"失败 {failedCount} 处。");
                txtFooterStatus.Text = reason + details + (fixedCount > 0 ? "已完成的修改保留。" : "") + "请重新扫描。";
                ShowToast(details);
            }

            try
            {
                operation = await BeginOperationAsync(doc, OperationKind.Repair);
                CancellationToken cancellationToken = operation.Token;
                progressAudit.Value = 0;
                string backupPath = null;
                if (SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix"))
                {
                    txtFooterStatus.Text = "正在建立并校验恢复点。按 Esc 可取消。";
                    await YieldToWordUiAsync(cancellationToken);
                    try
                    {
                        EnsureOperationDocumentIsActive(doc, cancellationToken);
                        await CreateOperationPointAsync(doc, BackupOperation.Repair, cancellationToken);
                        backupPath = lastBackupFile;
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

                // The user may have edited the document while the snapshot was being verified.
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

                if (!CurrentBatch())
                    throw new InvalidOperationException("预览、方案或期刊已变化，尚未写入任何修改。");
                if (selectionSession != null && !selectionSession.Matches(doc))
                    throw new InvalidOperationException(StaleScope);
                WordTitleProtection.Validate(doc, currentSnapshot, sortedIssues);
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
                        if (hasJournalRules && SettingsManager.Current.ActiveJournalId != journalId)
                            throw new InvalidOperationException("当前期刊已切换。");
                        if (!WordWriteGuard.TryValidateDocument(doc, out var beforeWrite))
                            throw new InvalidOperationException(beforeWrite);
                        if (bodyAtYield != null && (!bodyAtYield.Matches(doc) ||
                            (selectionSession != null && !selectionSession.AnchorMatches(currentResultContentStart))))
                            throw new InvalidOperationException("分批修复期间正文被其他操作改动，已保留完成的批次。");
                        int beforeBatch = fixedCount, scopedDelta = 0;
                        int limit = Math.Min(batchStart + batchSize, sortedIssues.Count);
                        // The body checkpoint detects text changes only. A user
                        // can also change the paragraph style while Word has control.
                        if (bodyAtYield != null)
                            WordTitleProtection.Validate(doc, currentSnapshot,
                                sortedIssues.GetRange(batchStart, limit - batchStart));
                        Action<IssueItem> checkJournal = null;
                        var slice = System.Diagnostics.Stopwatch.StartNew();
                        RunWithWordUiPaused(() =>
                        {
                            // Hold the same COM record until this slice (text, bookmarks
                            // and shading) has completed, including on early return.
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
                                    IssueItem issue = sortedIssues[i];
                                    if (issue.Type == "custom")
                                    {
                                        // Rebuild once per UI slice, after possible settings changes.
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
                                    catch (OperationCanceledException) { throw; }
                                    catch
                                    {
                                        if (issue.IsFixed) throw;
                                        failedCount++;
                                    }
                                }
                            }
                            finally
                            {
                                undo.EndCustomRecord();
                                if (selectionSession != null && fixedCount != beforeBatch)
                                {
                                    RecordScopeEdit(doc, scopedDelta, false);
                                    if (selectionSession.Body == null) throw new InvalidOperationException(StaleScope);
                                }
                            }
                        });

                        if (refreshProtection) break;
                        txtFooterStatus.Text = $"已处理 {batchEnd} / {sortedIssues.Count} 处，已修复 {fixedCount} 处。按 Esc 可取消。";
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
                    ReportInterrupted("修改可能改变参考文献或公式范围，已停止继续修改。");
                    return;
                }
                UpdatePendingCount();
                string scope = plan.Scope != null ? "选区" : plan.Filtered ? "筛选项" : isFullFix || currentModuleType == "all" ? "全部专项" : "本模块";
                if (selectedRules != null) scope += $"所选 {selectedRules.Count} 条规则";
                else if (preview != null) scope += "所选项";
                txtFooterStatus.Text = $"{scope}批量修复完成：成功 {fixedCount}，人工确认 {manualCount}（含重叠 {plan.ConflictCount}），跳过 {skippedCount}，失败 {failedCount}。" +
                    (selectedRules == null && preview == null ? "" : $" 未选 {batch.Changes.Length - sortedIssues.Count} 处。") +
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
                ReportInterrupted("批量修复已取消。");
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
                ReportInterrupted("批量修复已停止。" + ex.Message);
            }
            finally
            {
                EndOperation(operation);
            }
        }
    }
}

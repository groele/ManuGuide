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
        private void RunActiveScan(string moduleType) => RunUiAsync(() => RunScanAsync(moduleType));

        private Task<bool> RunFullScanAsync() => RunScanAsync("all");

        internal Task<bool> RunScanAsync(string moduleType, bool preserveFilter = false) =>
            RunScanCoreAsync(moduleType, preserveFilter, preserveFilter ? selectionSession : null);

        private async Task<bool> RunScanCoreAsync(string moduleType, bool preserveFilter, SelectionSession requested, bool refreshMarkers = true)
        {
            OperationCoordinator.Lease operation = null;
            bool published = false;
            if (!operations.CanStartScan) return false;
            if (moduleType == SelectionCleanupModule && requested == null)
            {
                ShowToast("请重新选中正文，再整理选区空格。");
                return false;
            }
            Word.Document doc = null;
            try
            {
                doc = GetActiveDocument();
            }
            catch (Exception)
            {
                txtFooterStatus.Text = "获取文档错误";
                ShowNotice("未找到活动 Word 文档，请确保已打开 Word 并在正文中工作！", "错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }

            if (doc == null) return false;

            try
            {
                operation = await BeginOperationAsync(doc, OperationKind.Scan);
                if (requested != null && !requested.Matches(doc))
                {
                    // No replacement scan started. Keep the pinned view, but retire writes.
                    published = true;
                    scanComplete = false;
                    currentSnapshot = null;
                    currentSnapshotDocument = null;
                    lastSingleEdit = null;
                    txtFooterStatus.Text = StaleScope;
                    ShowToast(StaleScope);
                    return false;
                }
                ++resultVersion;
                selectionSession = requested;
                if (requested != null)
                {
                    requested.Bounds = requested.Live;
                    requested.ScannedSelection = true;
                }
                currentModuleType = moduleType;
                txtTitleText.Text = ReviewTitle;
                PopulateModuleConfigPanel(moduleType);
                scanComplete = false;
                scanTruncated = false;
                currentIssues.Clear();
                reviewIndex = null;
                ignoredSuggestions.Clear();
                persistentIgnoredCount = 0;
                manuscriptIgnoreEntryCount = 0;
                activeIgnoreDocPath = null;
                manuscriptIgnoredRows.Children.Clear();
                panelManuscriptIgnoredDrawer.Visibility = Visibility.Collapsed;
                long progressGeneration = ResetIssueProgress();
                currentSnapshot = null;
                currentSnapshotDocument = null;
                lastSingleEdit = null;
                currentResultDocumentIdentity = null;
                currentResultDocument = null;
                currentProtectionRanges.Clear();
                hasCurrentProtectionSnapshot = false;
                itemsIssueList.ItemsSource = null;
                displayedReview = null;
                batchPicker.Display(null, "");
                if (!preserveFilter)
                {
                    updatingFilter = true;
                    try { txtIssueFilter.Clear(); cmbIssueState.SelectedIndex = 0; cmbIssueRule.SelectedIndex = 0; }
                    finally { updatingFilter = false; }
                }
                UpdateFilterHint();
                panelReviewNotes.Visibility = Visibility.Visible;
                txtReviewSummary.Text = "正在检查…";
                emptyScanState.Visibility = Visibility.Collapsed;

                txtFooterStatus.Text = "正在读取正文…";
                progressAudit.Value = 5;

                CancellationToken cancellationToken = operation.Token;
                // Default scans are read-only. Retain existing review marks
                // until the user explicitly requests cleanup.
                await YieldToWordUiAsync(cancellationToken);
                var progress = new Progress<int>(value =>
                {
                    if (progressGeneration != Interlocked.Read(ref issueProgressGeneration) ||
                        !operation.CanReport || operation.IsCancellationRequested ||
                        value < progressAudit.Value) return;
                    progressAudit.Value = value;
                    if (value < 100)
                    {
                        txtFooterStatus.Text = $"{GetScanPhaseText(value, moduleType == "all")} ({value}%)";
                    }
                });
                var issueProgress = CreateIssueProgressReporter(progressGeneration);
                ScanResult result = moduleType == SelectionCleanupModule
                    ? await ScanTextCleanupAsync(doc, requested.Bounds, progress, cancellationToken)
                    : await ScannerOrchestrator.ScanScopedAsync(
                        doc, moduleType, progress, issueProgress, cancellationToken, requested?.Bounds);
                EnsureOperationDocumentIsActive(doc, cancellationToken);
                // A limited review must not refresh marks elsewhere in the manuscript.
                string markerStatus = requested != null || !refreshMarkers ? "" : await RefreshProtectedMarkersForScanAsync(
                    doc, result, cancellationToken);
                if (requested != null && !requested.Matches(doc))
                {
                    txtFooterStatus.Text = StaleScope;
                    ShowToast(StaleScope);
                    return false;
                }
                EnsureOperationDocumentIsActive(doc, cancellationToken);

                Interlocked.Increment(ref issueProgressGeneration);
                try
                {
                    string docPath = doc.FullName;
                    if (ManuscriptIgnoreStore.CanPersistForPath(docPath))
                    {
                        activeIgnoreDocPath = docPath;
                        manuscriptIgnoreEntryCount = ManuscriptIgnoreStore.Load(docPath, activeIgnoreRecoveryDir).Count;
                        if (manuscriptIgnoreEntryCount > 0 && result.Issues != null)
                        {
                            persistentIgnoredCount = ManuscriptIgnoreStore.FilterIgnored(docPath, result.Issues, activeIgnoreRecoveryDir);
                        }
                    }
                }
                catch
                {
                }
                if (result.IsComplete && !result.WasTruncated && result.Snapshot != null)
                {
                    await WordTitleProtection.MarkAsync(doc, result.Snapshot, result.Issues, cancellationToken);
                    EnsureOperationDocumentIsActive(doc, cancellationToken);
                }
                scanComplete = result.IsComplete;
                scanTruncated = result.WasTruncated;
                currentSnapshot = result.Snapshot;
                currentSnapshotDocument = doc;
                BindResultDocument(doc, result.Snapshot);
                currentIssues = result.Issues;
                RebuildRuleChoices(preserveFilter);
                RefreshReview();

                progressAudit.Value = 100;
                published = true;
                bool actionable = result.IsComplete && !result.WasTruncated;
                string target = requested == null ? "" : "选区内";
                txtFooterStatus.Text = result.IsComplete
                    ? $"{target}共发现 {displayedReview.ScopeCount} 处建议，扫描耗时 {result.TotalDuration.TotalMilliseconds:F0} ms。点击建议可定位原文。"
                    : $"仅完成部分检查。{BuildIncompleteScanSummary(result)}。{target}已显示 {displayedReview.ScopeCount} 条建议，自动批量修复已停止。";
                if (result.WasTruncated)
                {
                    txtFooterStatus.Text += $" 另有 {result.SuppressedIssueCount} 个候选超出显示上限，自动批量修复已停止。";
                }
                else if (result.UsedResultCache)
                {
                    txtFooterStatus.Text += " 文档与规则未变化，已复用完整扫描缓存。";
                }
                else if (result.UsedSnapshotCache)
                {
                    txtFooterStatus.Text += " 已复用文档结构。";
                }
                if (persistentIgnoredCount > 0)
                {
                    txtFooterStatus.Text += $" 已按本稿忽略清单隐藏 {persistentIgnoredCount} 处。";
                }
                txtFooterStatus.Text += markerStatus;
                PopulateModuleConfigPanel(moduleType);
                ShowToast(actionable
                    ? $"{ReviewTitle}完成，共发现 {displayedReview.ScopeCount} 处建议。"
                    : "仅显示部分结果，请查看底部状态。");
                return actionable;
            }
            catch (OperationCanceledException)
            {
                if (operation?.CanReport == true)
                    txtFooterStatus.Text = "已取消扫描。";
                return false;
            }
            catch (Exception ex)
            {
                if (operation != null && !operation.CanReport) return false;
                txtFooterStatus.Text = "扫描失败";
                ShowNotice("扫描发生错误：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
            finally
            {
                if (!published && operation?.CanReport == true)
                {
                    // Invalidate dispatched batches before releasing the gate to the next request.
                    ResetIssueProgress();
                    itemsIssueList.ItemsSource = null;
                    displayedReview = null;
                    txtReviewSummary.Text = "尚无完整结果，可重新扫描。";
                    progressAudit.Value = 0;
                }
                EndOperation(operation);
            }
        }

        private void PopulateModuleConfigPanel(string moduleType)
        {
            var settings = SettingsManager.Current;
            txtModuleHint.Text = moduleType == SelectionCleanupModule
                ? "仅整理原选区。· 表示普通空格，建议保留有意留白的标题和姓名。"
                : moduleType == DiagnosticModuleRegistry.Science
                ? "数值与单位、上下标、变量斜体 · " + (settings.UseNativeSubscript ? "Word 原生角标" : "Unicode 角标")
                : moduleType == "sub"
                ? (settings.UseNativeSubscript ? "将 Unicode 角标转为 Word 原生上下标，外观可能相同。" : "使用 Unicode 角标，跳过已符合要求的字符。")
                : moduleType == "custom" ? "期刊规范 · " + (JournalStandards.Active(settings)?.Name ?? "未启用")
                : moduleType == "consistency" ? "只提示可能的问题。请结合分图、补充材料和期刊要求核对。"
                : moduleType == "cleanup" ? "· 表示普通空格，⍽ 表示不间断空格。防断行可在设置中开启。"
                : moduleType == "cap" ? $"常用拼写占比 {settings.CasingRatioThreshold}% · 缩写定义间隔 {settings.MaxAcronymLagCharacters} 字符" : "";
            txtModuleHint.Visibility = string.IsNullOrEmpty(txtModuleHint.Text) ? Visibility.Collapsed : Visibility.Visible;
        }

        private IProgress<IReadOnlyList<IssueItem>> CreateIssueProgressReporter(long generation)
        {
            var preview = new ScanPreview(ActiveScope);
            bool showRows = string.IsNullOrWhiteSpace(txtIssueFilter.Text) &&
                SelectedReviewFilter == ReviewFilter.All && string.IsNullOrEmpty(SelectedRuleId);
            var lease = ActiveOperation;
            return new Progress<IReadOnlyList<IssueItem>>(batch =>
            {
                if (generation != Interlocked.Read(ref issueProgressGeneration) ||
                    lease == null || !lease.CanReport || lease.IsCancellationRequested || batch == null) return;
                bool changed = preview.Add(batch, showRows);
                if (changed)
                {
                    itemsIssueList.ItemsSource = preview.Rows.ToArray();
                    emptyScanState.Visibility = Visibility.Collapsed;
                }
                txtReviewSummary.Text = preview.Count > preview.Rows.Count && showRows
                    ? $"预览 {preview.Rows.Count} 条，已收到 {preview.Count} 条建议。"
                    : $"已收到 {preview.Count} 条建议，等待扫描完成。";
            });
        }

        private static async Task<string> RefreshProtectedMarkersForScanAsync(
            Word.Document doc,
            ScanResult result,
            CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (result == null || !result.IsComplete || result.Snapshot == null ||
                !ProtectedRangeService.ShouldMarkSkippedFormulaRegions())
            {
                return string.Empty;
            }

            ProtectedMarkerRefreshResult markers = await ProtectedRangeService.RefreshProtectedMarkersAsync(
                doc,
                result.Snapshot.ProtectedRanges.Ranges,
                cancellationToken);
            if (markers.RemovedCount == 0 && markers.AppliedCount == 0 &&
                markers.FailedCount == 0 && markers.SuppressedCount == 0)
            {
                return string.Empty;
            }

            // Plugin-owned marker formatting dirties Word without changing text.
            // Treat that state as the snapshot baseline and prevent cache reuse.
            result.Snapshot.WasDocumentSaved = false;
            DocumentStateManager.InvalidateDocument(doc);
            string status = $" 已标记 {markers.AppliedCount} 个受保护公式区。";
            if (markers.AppliedCount == 0 && markers.RemovedCount > 0)
            {
                status = $" 已清理 {markers.RemovedCount} 个过期保护区标记。";
            }
            if (markers.SuppressedCount > 0)
            {
                status += $" 另有 {markers.SuppressedCount} 个超出 300 个标记预算。";
            }
            if (markers.FailedCount > 0)
            {
                status += $" {markers.FailedCount} 个区域标记失败。";
            }
            return status;
        }

        private long ResetIssueProgress()
        {
            long generation = Interlocked.Increment(ref issueProgressGeneration);
            return generation;
        }

        private static string BuildIncompleteScanSummary(ScanResult result)
        {
            var parts = new List<string>();
            if (result != null && result.FailedModules != null && result.FailedModules.Count > 0)
            {
                parts.Add(string.Join("、", result.FailedModules) + " 模块失败");
            }
            if (result != null && result.Warnings != null && result.Warnings.Count > 0)
            {
                parts.Add(string.Join("；", result.Warnings));
            }

            return parts.Count == 0 ? "存在未报告的扫描阶段错误" : string.Join("；", parts);
        }

        private static string GetScanPhaseText(int progress, bool fullScan)
        {
            if (progress < 12) return "正在读取正文";
            if (progress < 16) return "正在对齐引用域与正文位置";
            if (progress < 32) return "正在识别引用、公式和保护区";
            if (progress < 87) return "正在检查文本并按需读取格式";
            if (progress < 95) return fullScan ? "正在核对各专项结果" : "正在核对专项结果";
            return "正在确认文档是否发生变化";
        }
    }
}

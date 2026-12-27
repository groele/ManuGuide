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
        private void OnClearHighlightsRequested(string moduleType)
        {
            Dispatcher.Invoke(async () => { if (IsIdle) await ClearReviewMarksAsync(moduleType); });
        }

        private sealed class CleanupReporter : IProgress<CleanupProgress>
        {
            private readonly Action<CleanupProgress> update;
            internal CleanupProgress Last { get; private set; }
            internal CleanupReporter(Action<CleanupProgress> update) { this.update = update; }

            public void Report(CleanupProgress value)
            {
                Last = value;
                update(value);
            }

            internal string Removed
            {
                get
                {
                    if (Last == null) return "";
                    string result = $"已移除 {Last.RemovedBookmarks} 个书签";
                    if (Last.RemovedComments > 0) result += $"、{Last.RemovedComments} 条批注";
                    if (Last.PreservedShading > 0) result += $"，保留 {Last.PreservedShading} 处无法确认归属的底纹";
                    if (Last.RetainedBookmarks > 0) result += $"，保留 {Last.RetainedBookmarks} 个书签";
                    return result;
                }
            }
        }

        internal async Task ClearReviewMarksAsync(string moduleType)
        {
            OperationCoordinator.Lease operation = null;
            CleanupReporter reporter = null;
            try
            {
                Word.Document doc = GetActiveDocument();
                if (doc == null) { ShowToast("请先打开要清理的文档。"); return; }
                operation = await BeginOperationAsync(doc, OperationKind.Cleanup);
                ResetIssueProgress();
                Visibility = Visibility.Visible;
                if (host == null && Globals.ThisAddIn?.CustomPane != null) Globals.ThisAddIn.CustomPane.Visible = true;
                bool recover = SettingsManager.IsRuleEnabled("global", "recover_orphan_shading");
                txtFooterStatus.Text = recover ? "正在查找书签和旧版底纹…" : "正在查找校对标记…";
                progressAudit.IsIndeterminate = true;
                progressAudit.Value = 0;
                reporter = new CleanupReporter(value =>
                {
                    if (!ReferenceEquals(ActiveOperation, operation) || operation.IsCancellationRequested) return;
                    progressAudit.IsIndeterminate = value.Total <= 0;
                    if (value.Total > 0) progressAudit.Value = Math.Max(0, Math.Min(100, 100.0 * value.Processed / value.Total));
                    string processed = value.Total > 0 ? $" {value.Processed}/{value.Total}" : "…";
                    txtFooterStatus.Text = value.Stage + processed + " · " + reporter.Removed;
                });
                await YieldToWordUiAsync(operation.Token);
                try
                {
                    await ShadingManager.ClearPluginTracesAsync(doc, moduleType, operation.Token, recover, reporter);
                }
                finally
                {
                    // A cancellation can occur after Word has deleted part of the set.
                    DocumentStateManager.InvalidateDocument(doc);
                    if (operation.CanReport && (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(currentModuleType, "all", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(moduleType, currentModuleType, StringComparison.OrdinalIgnoreCase)))
                        ClearCurrentDocumentView("标记状态已变更，请重新扫描。");
                }
                if (!operation.CanReport) return;
                progressAudit.Value = 100;
                txtFooterStatus.Text = "清理完成，" + reporter.Removed + "。";
                ShowToast(txtFooterStatus.Text);
            }
            catch (OperationCanceledException)
            {
                if (operation?.CanReport != true) return;
                string count = reporter?.Last == null ? "" : "，" + reporter.Removed;
                txtFooterStatus.Text = "清理已取消" + count + "。可再次清理剩余标记。";
                ShowToast(txtFooterStatus.Text);
            }
            catch (Exception ex)
            {
                if (operation?.CanReport == false) return;
                string count = reporter?.Last == null ? "" : "，" + reporter.Removed;
                txtFooterStatus.Text = "清理未全部完成" + count + "。";
                ShowNotice(txtFooterStatus.Text + "\n" + ex.Message, "ManuCheck", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            finally
            {
                EndOperation(operation);
            }
        }
    }
}

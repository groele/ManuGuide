using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        internal BackupIdentity.Transfer PendingTransfer { get; private set; }
        private const int IssuePageSize = 25;
        private string[] inspectionNotes;
        private int issueStart;

        private async void InspectHistory_Click(object sender, RoutedEventArgs e) => await InspectHistoryAsync();

        internal async Task InspectHistoryAsync()
        {
            if (!IsIdle || ManagingBackups || ReadingBackup || historyPath == null || !MatchesActiveManuscript()) return;
            string original = historyPath, destination = LookingUp ? anchorPath : null;
            bool eligible = false;
            await TimelineWork("正在只读检查备份…", (doc, token) =>
            {
                eligible = destination != null && CanContinue(doc, destination);
                return Task.Run(() => BackupInspection.Scan(original, TimelineDirectory, eligible ? destination : null, token), token);
            }, result => ShowInspection(result, destination != null && !eligible));
        }

        private static bool CanContinue(Word.Document doc, string path) =>
            doc != null && doc.FullName == path && !string.IsNullOrEmpty(doc.Path) && doc.Saved && !doc.ReadOnly &&
            !DocumentBackupService.IsCloudPath(path) && path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) &&
            new DocumentBackupService.WordSource(doc).CanExportDocx;

        internal void ShowInspection(BackupInspection result, bool needsLocalDocument = false)
        {
            ShowManagement(false);
            spacePage.Visibility = Visibility.Collapsed;
            inspectionPage.Visibility = Visibility.Visible;
            var transfer = PendingTransfer = result.Transfer;
            bool available = transfer != null;
            inspectionSummary.Text = $"已通过校验 {result.Verified} / {result.Count} 份";
            inspectionSummary.ToolTip = result.Location;
            inspectionCounts.Text = $"未通过 {result.Failed} · 旧版 {result.Legacy} · 备注不可读 {result.Protected}";
            inspectionNotes = result.Issues;
            ShowIssuePage(0);
            inspectionMessage.Text = result.Explanation;
            historyTitle.Text = available ? (transfer.Resuming ? "恢复接续" : "接续旧备份") : "备份检查";
            transferDetails.Visibility = available ? Visibility.Visible : Visibility.Collapsed;
            applyManagement.Visibility = available ? Visibility.Visible : Visibility.Collapsed;
            cancelManagement.Content = available ? "取消" : "返回时间线";
            managementButtons.Columns = available ? 2 : 1;
            if (available)
            {
                originalLocation.Text = transfer.OldPath;
                targetLocation.Text = transfer.NewPath;
                transferPolicy.Text = transfer.Policy;
                confirmDifferent.IsChecked = false;
                confirmDifferent.Visibility = transfer.ExactMatch ? Visibility.Collapsed : Visibility.Visible;
                applyManagement.Content = transfer.Resuming ? "完成接续…" : "接续备份…";
                applyManagement.IsEnabled = transfer.ExactMatch;
                historyStatus.Text = "核对副本　" + transfer.ComparedWith + "\n只接续备份和原计划，Git 历史保持独立。";
            }
            else
            {
                historyStatus.Text = needsLocalDocument
                    ? "如需接续，请先保存并打开可编辑的本地 DOCX。"
                    : "检查未改动任何文件。";
            }
            inspectionPage.ScrollToHome();
        }

        private void ShowIssuePage(int start)
        {
            int total = inspectionNotes.Length;
            issueStart = start;
            inspectionIssues.ItemsSource = inspectionNotes.Skip(start).Take(IssuePageSize).ToArray();
            inspectionPages.Visibility = total > IssuePageSize ? Visibility.Visible : Visibility.Collapsed;
            priorIssuePage.IsEnabled = start > 0;
            nextIssuePage.IsEnabled = start + IssuePageSize < total;
            issuePageRange.Text = total == 0 ? "" : $"{start + 1}–{Math.Min(start + IssuePageSize, total)} / {total}";
        }

        private void IssuePage_Click(object sender, RoutedEventArgs e)
        {
            int start = issueStart + (sender == nextIssuePage ? IssuePageSize : -IssuePageSize);
            if (inspectionNotes == null || start < 0 || start >= inspectionNotes.Length) return;
            ShowIssuePage(start);
            (nextIssuePage.IsEnabled ? nextIssuePage : priorIssuePage).Focus();
            inspectionPages.BringIntoView();
        }

        private void ResetInspection()
        {
            PendingTransfer = null;
            inspectionPage.Visibility = transferDetails.Visibility = Visibility.Collapsed;
            inspectionIssues.ItemsSource = null;
            inspectionNotes = null;
            inspectionPages.Visibility = Visibility.Collapsed;
            inspectionSummary.ToolTip = null;
            originalLocation.Text = targetLocation.Text = transferPolicy.Text = inspectionMessage.Text = "";
            applyManagement.Visibility = Visibility.Visible;
            cancelManagement.Content = "取消";
            managementButtons.Columns = 2;
        }

        private void ConfirmDifferent_Click(object sender, RoutedEventArgs e)
        {
            if (PendingTransfer != null) applyManagement.IsEnabled = PendingTransfer.ExactMatch || confirmDifferent.IsChecked == true;
        }

        private async Task ConfirmTransferAsync()
        {
            var pending = PendingTransfer;
            if (pending == null || (!pending.ExactMatch && confirmDifferent.IsChecked != true)) return;
            string question = $"将原稿的备份和计划接续到当前稿件吗？\n\n原稿　{pending.OldPath}\n当前　{pending.NewPath}\n" +
                $"计划　{pending.Policy}\n\n接续后请从新位置查看历史。不会改写 DOCX 或合并 Git 节点。";
            if (!ConfirmDiscard(question, "接续备份") || pending != PendingTransfer || !IsIdle || !MatchesActiveManuscript()) return;
            await CommitTransferAsync(pending);
        }

        internal async Task CommitTransferAsync(BackupIdentity.Transfer pending)
        {
            if (!IsIdle || pending == null || pending != PendingTransfer || !MatchesActiveManuscript() ||
                (!pending.ExactMatch && confirmDifferent.IsChecked != true)) return;
            bool committed = false;
            await TimelineWork("正在复核稿件与备份位置…", async (doc, token) =>
            {
                if (!CanContinue(doc, pending.NewPath) || pending.OldPath != historyPath)
                    throw new IOException("稿件状态已变化，请保存后重新检查。");
                EnsureOperationDocumentIsActive(doc, token);
                var dispatcher = Dispatcher;
                await Task.Run(() => pending.Commit(token, () => dispatcher.Invoke(() =>
                {
                    EnsureOperationDocumentIsActive(doc, token);
                    if (pending != PendingTransfer || !IsCurrentWindow || !InTimeline || !ReferenceEquals(GetActiveDocument(), doc) ||
                        !doc.Saved || doc.ReadOnly || doc.FullName != pending.NewPath)
                        throw new IOException("确认期间稿件状态已变化，请重新检查。");
                })), token);
                committed = true;
                TimedBackupPlan.ForgetInactive(doc);
                return pending;
            }, done => EndManagement());
            if (!committed || !InTimeline || anchorPath != pending.NewPath) return;
            // A window switch after the generation swap can retire the UI lease,
            // but cannot undo the disk commit. Never leave a replayable prompt.
            if (PendingTransfer == pending)
            {
                EndManagement();
                historyStatus.Text = "备份已接续。请返回当前稿件查看时间线。";
            }
            if (IsCurrentWindow)
            {
                LoadTimedBackup();
                await OpenTimelineAsync(cleanupReport: "已接续原稿的备份和定时计划，当前文档未改动。");
            }
        }
    }
}

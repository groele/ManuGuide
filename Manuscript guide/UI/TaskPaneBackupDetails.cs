using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private const string PinnedFilter = "已固定";
        private const string PointsFilter = "操作恢复点";
        private void ViewRestorePoints_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            RunUiAsync(() => OpenTimelineAsync(points: true));
        }

        private static string PointSummary()
        {
            var active = new[] {
                SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix") ? "批量修复" : null,
                SettingsManager.IsRuleEnabled("global", "point_before_format") ? "应用排版" : null,
                SettingsManager.IsRuleEnabled("global", "point_before_restore") ? "恢复" : null
            }.Where(s => s != null).ToArray();
            return active.Length == 0 ? "已关闭。可在全局规则中启用。" :
                "在" + string.Join("、", active) + "前保留副本。可在全局规则中调整。";
        }

        internal async Task<bool> CreateOperationPointAsync(Word.Document doc, BackupOperation kind, CancellationToken token,
            bool required = false)
        {
            if (kind != BackupOperation.Repair)
            {
                string rule = kind == BackupOperation.Formatting ? "point_before_format" : "point_before_restore";
                if ((!required && !SettingsManager.IsRuleEnabled("global", rule)) || doc == null || string.IsNullOrEmpty(doc.Path) ||
                    !doc.Name.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                    DocumentBackupService.IsCloudPath(doc.FullName) || doc.FullName.StartsWith(@"\\")) return false;
                // Restoring a copy is non-destructive. A lost or protected original
                // must never make recovery of a readable earlier version impossible.
                if (kind == BackupOperation.Restore && (doc.ReadOnly || !File.Exists(doc.FullName) ||
                    !new DocumentBackupService.WordSource(doc).CanExportDocx)) return false;
            }
            EnsureOperationDocumentIsActive(doc, token);
            string point = await DocumentBackupService.CreateAsync(new DocumentBackupService.WordSource(doc),
                TimelineDirectory, token, operation: kind, liveSnapshot: required);
            EnsureOperationDocumentIsActive(doc, token);
            RememberBackup(doc, point);
            return true;
        }
        private BackupSpace space;
        private bool ManagingBackups => managementButtons.Visibility == Visibility.Visible;

        private void ShowManagement(bool editing)
        {
            historyTools.Visibility = historyList.Visibility = historyEmpty.Visibility = Visibility.Collapsed;
            inspectHistory.Visibility = refreshHistory.Visibility = lookupBackups.Visibility = Visibility.Collapsed;
            versionCommands.Visibility = historyActions.Visibility = Visibility.Collapsed;
            managementButtons.Visibility = Visibility.Visible;
            detailsEditor.Visibility = editing ? Visibility.Visible : Visibility.Collapsed;
            spacePage.Visibility = editing ? Visibility.Collapsed : Visibility.Visible;
            applyManagement.Content = editing ? "保存" : "清理所选…";
            applyManagement.IsEnabled = editing;
            historyTitle.Text = editing ? "名称与备注" : "管理备份空间";
        }

        private void EndManagement()
        {
            if (!ManagingBackups) return;
            ResetInspection();
            detailsEditor.Visibility = spacePage.Visibility = managementButtons.Visibility = Visibility.Collapsed;
            refreshHistory.Visibility = lookupBackups.Visibility = historyActions.Visibility = Visibility.Visible;
            space = null;
            spaceList.ItemsSource = null;
            spaceBreakdown.ItemsSource = null;
            detailsName.Clear();
            detailsNotes.Clear();
        }

        private void UpdateVersionActions()
        {
            var entry = SelectedBackup;
            bool editable = entry != null && !entry.Details.Unavailable;
            editDetails.IsEnabled = pinBackup.IsEnabled = editable;
            pinBackup.Content = entry?.Pinned == true ? "取消固定" : "固定";
            manageSpace.IsEnabled = allBackups.Count != 0;
            manageSpace.ToolTip = $"本稿 {allBackups.Count} 份备份 · {BackupEntry.FormatSize(allBackups.Sum(e => e.Length))}";
            versionCommands.Visibility = allBackups.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
            if (entry?.Details.Unavailable == true) historyStatus.Text = "版本信息无法读取，已暂停此副本的轮换和清理。";
        }

        private void EditDetails_Click(object sender, RoutedEventArgs e)
        {
            var entry = SelectedBackup;
            if (!IsIdle || entry == null || entry.Details.Unavailable) return;
            ShowManagement(true);
            detailsWhen.Text = entry.When + " · " + entry.Kind + " · " + entry.Size;
            detailsName.Text = entry.Title;
            detailsNotes.Text = entry.Notes;
            detailsPin.IsChecked = entry.Pinned;
            historyStatus.Text = "留空名称可恢复时间标签。重要版本请同时勾选固定。";
            detailsEditor.ScrollToHome();
            detailsName.Focus();
            detailsName.SelectAll();
        }

        private void PinBackup_Click(object sender, RoutedEventArgs e)
        {
            var entry = SelectedBackup;
            if (entry != null) RunUiAsync(() => SaveDetailsAsync(entry.Title, entry.Notes, !entry.Pinned));
        }

        internal async Task SaveDetailsAsync(string name, string notes, bool pinned)
        {
            var entry = SelectedBackup;
            if (!IsIdle || entry == null || entry.Details.Unavailable || historyPath == null) return;
            string path = historyPath;
            string target = (compareTarget.SelectedItem as BackupEntry)?.FileName;
            string kind = FilterKind == PinnedFilter && !pinned ? null : FilterKind;
            await TimelineWork("正在保存版本信息…", (doc, token) => Task.Run(() =>
            {
                entry.Details.Save(entry, name, notes, pinned, token);
                return BackupTimeline.List(path, TimelineDirectory, token);
            }, token), entries =>
            {
                EndManagement();
                BindHistory(entries, entry.FileName, target, kind);
                if (SelectedBackup != null) historyStatus.Text = pinned ? "已固定，不参与轮换和清理。" :
                    entry.Pinned ? "已取消固定，定时副本将按保留规则轮换。" : "版本信息已保存。";
            });
        }

        private void ManageSpace_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || allBackups.Count == 0) return;
            ShowManagement(false);
            space = new BackupSpace(allBackups, anchorPath);
            spaceTotal.Text = $"本稿 {allBackups.Count} 份 DOCX · {BackupEntry.FormatSize(space.Total)}";
            spaceBreakdown.ItemsSource = allBackups.GroupBy(x => x.Kind)
                .Select(g => g.Key + " " + BackupEntry.FormatSize(g.Sum(x => x.Length))).ToArray();
            spaceList.ItemsSource = space.Items;
            SpaceSelection_Click(null, null);
        }

        private void SpaceSelection_Click(object sender, RoutedEventArgs e)
        {
            if (space == null) return;
            var items = space.Items.Where(i => i.CanRemove && i.Selected).ToArray();
            applyManagement.IsEnabled = items.Length != 0;
            historyStatus.Text = items.Length == 0 ? "已固定和最新的副本不参与清理。" :
                $"已选 {items.Length} 份 · 可清理 {BackupEntry.FormatSize(items.Sum(i => i.Entry.Length))}。清理后无法撤销。";
        }

        private void CancelManagement_Click(object sender, RoutedEventArgs e)
        {
            EndManagement();
            ClearComparison();
            historyList.Focus();
        }

        private async void ApplyManagement_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || !ManagingBackups || !MatchesActiveManuscript()) return;
            if (inspectionPage.Visibility == Visibility.Visible)
            {
                await ConfirmTransferAsync();
                return;
            }
            if (space == null)
            {
                await SaveDetailsAsync(detailsName.Text, detailsNotes.Text, detailsPin.IsChecked == true);
                return;
            }
            string path = historyPath;
            var items = space.Items.Where(i => i.Selected && i.CanRemove).Select(i => i.Entry).ToArray();
            if (items.Length == 0) return;
            string list = string.Join("\n", items.Take(5).Select(item => "• " + item));
            if (items.Length > 5) list += $"\n另有 {items.Length - 5} 份";
            if (!ConfirmDiscard($"永久删除“{historySource.Text}”的 {items.Length} 份备份（{BackupEntry.FormatSize(items.Sum(i => i.Length))}）？\n\n" +
                list + "\n\n此操作无法撤销。原稿和稿件版本历史保持不变。", "清理所选备份") ||
                !ManagingBackups || path != historyPath || !MatchesActiveManuscript()) return;

            string active = anchorPath;
            BackupSpace.Result completed = null;
            await TimelineWork("正在逐份校验并清理…", (doc, token) => Task.Run(() =>
                BackupSpace.Clean(path, TimelineDirectory, items, token, active), token),
                result =>
                {
                    completed = result;
                    EndManagement();
                    ClearComparison();
                });
            if (completed != null && InTimeline && historyPath == path && anchorPath == active && IsCurrentWindow)
            {
                string report = $"已删除 {completed.Removed} 份（{BackupEntry.FormatSize(completed.Bytes)}），跳过 {completed.Skipped} 份。";
                await OpenTimelineAsync(path, refresh: true, cleanupReport: report + (completed.Cancelled ? "已停止。" : ""));
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void HistorySelection_Changed(object sender, SelectionChangedEventArgs e)
        {
            var selected = SelectedBackup;
            var targets = new List<object>();
            if (!LookingUp) targets.Add("当前稿件（含未保存编辑）");
            if (selected != null) targets.AddRange(allBackups.Where(x => x != selected));
            compareTarget.ItemsSource = targets;
            compareTarget.SelectedIndex = targets.Count == 0 ? -1 : 0;
            ClearComparison();
        }

        private void CompareTarget_Changed(object sender, SelectionChangedEventArgs e)
        {
            compareBackup.IsEnabled = SelectedBackup != null && compareTarget.SelectedIndex >= 0;
        }

        private void ClearComparison()
        {
            comparison = null;
            restoredFile = null;
            beforeText.Inlines.Clear();
            afterText.Inlines.Clear();
            historyDiff.Visibility = Visibility.Collapsed;
            historyList.Visibility = Visibility.Visible;
            historyTools.Visibility = Visibility.Visible;
            refreshHistory.Content = hasNewBackup ? "有新备份" : "刷新";
            historyTitle.Text = "恢复时间线";
            inspectHistory.Content = LookingUp ? "检查与接续" : "检查备份";
            inspectHistory.Visibility = historyPath == null ? Visibility.Collapsed : Visibility.Visible;
            historyFolder.Content = "打开备份目录";
            compareBackup.Content = "比较差异";
            var selected = SelectedBackup;
            previewBody.Clear();
            historyPreview.Visibility = Visibility.Collapsed;
            previewBackup.Content = "预览正文";
            previewBackup.IsEnabled = restoreBackup.IsEnabled = selected != null;
            compareBackup.IsEnabled = selected != null && compareTarget.SelectedIndex >= 0;
            historyFolder.IsEnabled = !LookingUp || selected != null;
            historyTarget.Visibility = selected == null || compareTarget.Items.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
            historyStatus.Text = selected == null ? "" :
                LookingUp ? "跨盘移动后可点“检查与接续”。恢复时另存为新稿。" : "双击可预览正文，恢复时另存为新稿。";
            UpdateVersionActions();
        }

        internal void ShowPreview(string text)
        {
            ClearComparison();
            inspectHistory.Visibility = versionCommands.Visibility = Visibility.Collapsed;
            historyTools.Visibility = Visibility.Collapsed;
            refreshHistory.Content = "重新读取";
            historyList.Visibility = Visibility.Collapsed;
            historyPreview.Visibility = Visibility.Visible;
            historyTitle.Text = "正文预览";
            previewLabel.Text = SelectedBackup.ToString();
            previewBody.Text = string.IsNullOrWhiteSpace(text) ? "（正文为空）" : text;
            previewBody.ScrollToHome();
            previewBackup.Content = "返回时间线";
            historyStatus.Text = "预览按接受修订后的文字显示。恢复会保留原有格式、批注和修订。";
        }

        internal void ShowComparison(ManuscriptComparison result)
        {
            ClearComparison();
            inspectHistory.Visibility = versionCommands.Visibility = Visibility.Collapsed;
            historyTools.Visibility = Visibility.Collapsed;
            refreshHistory.Content = "重新比较";
            historyTitle.Text = "比较差异";
            historyList.Visibility = historyTarget.Visibility = Visibility.Collapsed;
            historyDiff.Visibility = Visibility.Visible;
            compareBackup.Content = "返回时间线";
            diffCategory.ItemsSource = new[] { $"正文 ({result.Changes.Count})", $"格式 ({result.Layout.Formats.Count})",
                $"图片 ({result.Layout.Pictures.Count})" };
            diffCategory.SelectedIndex = result.Changes.Count > 0 ? 0 : result.Layout.Formats.Count > 0 ? 1 :
                result.Layout.Pictures.Count > 0 ? 2 : 0;
            comparison = result;
            DiffCategory_Changed(null, null);
        }

        private void DiffCategory_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (comparison == null) return;
            changeIndex = 0;
            var result = comparison;
            int added = result.Changes.Count(row => row.Left == null);
            int removed = result.Changes.Count(row => row.Right == null);
            int edited = result.Changes.Count - added - removed;
            string summary = result.Changes.Count == 0 ? "" : $"改写 {edited} 段 · 新增 {added} 段 · 删除 {removed} 段\n";
            historyStatus.Text = (diffCategory.SelectedIndex == 0 ? summary : diffCategory.SelectedIndex == 1 ?
                "比较已对齐段落的字体、字号和段落属性。\n" : "比较正文嵌入图片的内容与尺寸。\n") +
                (result.Layout.Warning ?? "恢复时使用上方备份。");
            RenderChange();
        }

        private void MoveChange_Click(object sender, RoutedEventArgs e)
        {
            if (comparison == null) return;
            int next = changeIndex + (sender == nextChange ? 1 : -1);
            if (next < 0 || next >= DisplayedChanges.Count) return;
            changeIndex = next;
            RenderChange();
        }

        private void RenderChange()
        {
            var rows = DisplayedChanges;
            int count = rows.Count;
            bool layout = diffCategory.SelectedIndex != 0;
            previousChange.IsEnabled = changeIndex > 0;
            nextChange.IsEnabled = changeIndex + 1 < count;
            changeCount.Text = count > 0 ? $"{changeIndex + 1} / {count} 处" : layout ?
                (comparison.Layout.Warning == null ? "未发现变化" : "部分未比较") : comparison.Complete ? "正文一致" : "未完整比较";
            var row = count > 0 ? rows[changeIndex] : null;
            string Caption(object item) => item is BackupEntry entry ? entry.DisplayName : "当前稿件";
            beforeLabel.ToolTip = SelectedBackup.ToString();
            afterLabel.ToolTip = compareTarget.SelectedItem.ToString();
            beforeLabel.Text = "所选备份 · " + Caption(SelectedBackup) + Paragraph(row?.LeftNumber);
            afterLabel.Text = "比较对象 · " + Caption(compareTarget.SelectedItem) + Paragraph(row?.RightNumber);
            changeScroll.ScrollToTop();
            if (row == null)
            {
                beforeText.Text = layout ? comparison.Layout.Warning ?? "所检查的项目未发现差异。" :
                    comparison.Complete ? "可见正文相同。批注、页眉和页脚未比较。" : comparison.Summary;
                afterText.Text = "";
                return;
            }
            if (layout)
            {
                beforeText.Text = row.Left;
                afterText.Text = row.Right;
                return;
            }
            row.Highlights(out var left, out var right);
            if (row.Left == null && row.Right.Length > 0) right.Add(new ComparisonRow.Span(0, row.Right.Length));
            if (row.Right == null && row.Left.Length > 0) left.Add(new ComparisonRow.Span(0, row.Left.Length));
            RenderSide(beforeText, row.Left, left, true);
            RenderSide(afterText, row.Right, right, false);
        }

        private static void RenderSide(TextBlock text, string value, List<ComparisonRow.Span> spans, bool before)
        {
            text.Inlines.Clear();
            if (string.IsNullOrEmpty(value)) { text.Text = value == null ? "（无此段）" : "（空段）"; return; }
            if (spans.Count == 0) { text.Text = value; return; }
            int start = 0;
            foreach (var span in spans)
            {
                if (span.Start > start) text.Inlines.Add(new Run(value.Substring(start, span.Start - start)));
                var run = new Run(value.Substring(span.Start, span.End - span.Start))
                {
                    FontWeight = FontWeights.SemiBold,
                    TextDecorations = before ? TextDecorations.Strikethrough : TextDecorations.Underline
                };
                run.SetResourceReference(TextElement.ForegroundProperty, before ? "PanePriority" : "PaneSuccess");
                text.Inlines.Add(run);
                start = span.End;
            }
            if (start < value.Length) text.Inlines.Add(new Run(value.Substring(start)));
        }

        private async void RestoreBackup_Click(object sender, RoutedEventArgs e)
        {
            var selected = SelectedBackup;
            string original = historyPath;
            if (!IsIdle || selected == null || original == null) return;
            try
            {
                if (!MatchesActiveManuscript()) return;
                var picker = new SaveFileDialog
                {
                    Title = "恢复所选备份为新稿 · " + selected, Filter = "Word 文档 (*.docx)|*.docx",
                    DefaultExt = ".docx", AddExtension = true, CheckPathExists = true, RestoreDirectory = true,
                    FileName = Path.GetFileNameWithoutExtension(historySource.Text) + selected.Created.ToString("_恢复_yyyyMMdd_HHmmss") + ".docx"
                };
                picker.FileOk += (s, args) =>
                {
                    if (!File.Exists(picker.FileName)) return;
                    args.Cancel = true;
                    ShowNotice("此文件已存在，请使用新文件名。", "恢复为副本", MessageBoxButton.OK, MessageBoxImage.Information);
                };
                picker.OverwritePrompt = false;
                if (picker.ShowDialog() != true || original != historyPath || selected != SelectedBackup) return;
                string destination = picker.FileName;
                bool protectedOriginal = false;
                await TimelineWork("正在校验并恢复副本…", async (doc, token) =>
                {
                    if (!LookingUp)
                        protectedOriginal = await CreateOperationPointAsync(doc, BackupOperation.Restore, token);
                    EnsureOperationDocumentIsActive(doc, token);
                    await Task.Run(() => selected.Restore(original, destination, token), token);
                    return destination;
                }, path =>
                {
                    restoredFile = path;
                    historyStatus.Text = "已恢复为 " + Path.GetFileName(path) +
                        (protectedOriginal ? "。已保留恢复前的稿件。" : "。原稿未改动。");
                    historyFolder.Content = "查看恢复的文件";
                });
            }
            catch (Exception ex) { historyStatus.Text = "无法选择恢复位置。" + ex.Message; }
        }

        private void HistoryFolder_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string file = restoredFile ?? SelectedBackup?.FileName;
                if (file == null) { OpenCurrentBackupDirectory(); return; }
                if (restoredFile == null) SelectedBackup.CheckUnchanged();
                PackageReader.ValidateLocal(file);
                Process.Start(new ProcessStartInfo("explorer.exe", "/select,\"" + file + "\"") { UseShellExecute = true });
            }
            catch (Exception) { historyStatus.Text = "无法打开所选文件的位置，请刷新时间线。"; }
        }

        private async void PreviewBackup_Click(object sender, RoutedEventArgs e) => await PreviewBackupAsync();

        internal async Task PreviewBackupAsync(bool refresh = false)
        {
            if (!refresh && historyPreview.Visibility == Visibility.Visible) { ClearComparison(); return; }
            var selected = SelectedBackup;
            if (selected == null) return;
            await TimelineWork("正在读取备份正文…", (doc, token) =>
                Task.Run(() => PackageReader.VersionText(selected.Read(token), token), token), ShowPreview);
        }

        private async void CompareBackup_Click(object sender, RoutedEventArgs e) => await CompareBackupAsync();

        internal async Task CompareBackupAsync(bool refresh = false)
        {
            if (!refresh && comparison != null) { ClearComparison(); return; }
            var selected = SelectedBackup;
            if (selected == null || compareTarget.SelectedIndex < 0) return;
            var target = compareTarget.SelectedItem as BackupEntry;
            if (LookingUp && target == null) return;
            await TimelineWork("正在比较正文、格式和图片…", (doc, token) =>
            {
                string snapshot = null;
                if (target == null)
                {
                    var live = new DocumentBackupService.WordSource(doc);
                    if (!live.CanExportDocx) throw new InvalidOperationException("当前文档不支持导出快照，请选择其他备份比较。");
                    snapshot = live.ExportFlatOpc();
                }
                return Task.Run(() => ManuscriptVersionStore.CompareBytes(selected.Read(token),
                    target != null ? target.Read(token) : DocumentBackupService.ComparisonSnapshot(snapshot, token), token), token);
            }, ShowComparison);
        }

        private IReadOnlyList<ComparisonRow> DisplayedChanges => diffCategory.SelectedIndex == 1 ?
            (IReadOnlyList<ComparisonRow>)comparison.Layout.Formats : diffCategory.SelectedIndex == 2 ?
            comparison.Layout.Pictures : comparison.Changes;

        private static string Paragraph(int? number) => number > 0 ? $" · 第 {number} 段" : "";
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using Manuscript_guide.Services;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private string historyPath, restoredFile;
        private ManuscriptComparison comparison;
        private int changeIndex;
        private BackupEntry SelectedBackup => historyList.SelectedItem as BackupEntry;
        private bool InTimeline => timeline.Visibility == Visibility.Visible;

        private void CloseTimeline()
        {
            if (!InTimeline) return;
            timeline.Visibility = Visibility.Collapsed;
            settingsBody.Visibility = settingsActions.Visibility = Visibility.Visible;
            historyList.ItemsSource = null;
            compareTarget.ItemsSource = null;
            historyPath = restoredFile = null;
            ClearComparison();
        }

        private void TimelineBack_Click(object sender, RoutedEventArgs e)
        {
            if (comparison != null || historyPreview.Visibility == Visibility.Visible) { ClearComparison(); historyList.Focus(); }
            else CloseTimeline();
        }

        private async void OpenTimeline_Click(object sender, RoutedEventArgs e) => await OpenTimelineAsync();

        private async Task OpenTimelineAsync()
        {
            if (!IsIdle) return;
            settingsBody.Visibility = settingsActions.Visibility = Visibility.Collapsed;
            timeline.Visibility = Visibility.Visible;
            string prior = SelectedBackup?.FileName;
            historyList.ItemsSource = null;
            historyEmpty.Visibility = Visibility.Collapsed;
            historySource.Text = "";
            historyPath = null;
            ClearComparison();
            await TimelineWork("正在读取备份…", (doc, token) =>
            {
                if (string.IsNullOrEmpty(doc.Path) || !doc.Name.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请先将当前稿件保存为 DOCX。");
                historyPath = doc.FullName;
                string path = historyPath;
                historySource.Text = doc.Name;
                return Task.Run(() => BackupTimeline.List(path, DocumentBackupService.RecoveryDirectory, token), token);
            }, entries => BindHistory(entries, prior));
        }

        internal void BindHistory(IReadOnlyList<BackupEntry> entries, string prior)
        {
            historyList.ItemsSource = entries;
            historyEmpty.Visibility = entries.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            historyList.SelectedItem = entries.FirstOrDefault(x => x.FileName == prior) ?? entries.FirstOrDefault();
            if (SelectedBackup != null) historyList.ScrollIntoView(SelectedBackup);
            ClearComparison();
        }

        private async void TimelineSave_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            await CreateManualBackupAsync();
            if (InTimeline && IsCurrentWindow) await OpenTimelineAsync();
        }

        private async Task TimelineWork<T>(string message, Func<Word.Document, CancellationToken, Task<T>> start, Action<T> done)
        {
            if (!IsIdle) { historyStatus.Text = "请等待当前操作完成。"; return; }
            OperationCoordinator.Lease lease = null;
            var restoreFooter = CaptureReviewFooter();
            try
            {
                var doc = host == null ? null : GetActiveDocument();
                if (doc == null || (historyPath != null && historyPath != doc.FullName))
                    throw new InvalidOperationException("当前稿件已切换，请刷新时间线。");
                timeline.IsEnabled = false;
                lease = await BeginOperationAsync(doc, OperationKind.CompareFiles);
                historyStatus.Text = txtFooterStatus.Text = message;
                progressAudit.IsIndeterminate = true;
                var result = await start(doc, lease.Token);
                EnsureOperationDocumentIsActive(doc, lease.Token);
                if (InTimeline && historyPath == doc.FullName) done(result);
                else if (InTimeline) historyStatus.Text = "稿件路径已变更，请刷新时间线。";
            }
            catch (OperationCanceledException) { if (InTimeline) historyStatus.Text = "操作已取消，请刷新时间线。"; }
            catch (Exception ex)
            {
                if (InTimeline) historyStatus.Text = ex is InvalidOperationException || ex is IOException ?
                    ex.Message : "操作未完成，请检查文件、文档保护状态和访问权限。";
                Debug.WriteLine(ex);
            }
            finally
            {
                EndOperation(lease);
                if (!operations.IsClosed) { timeline.IsEnabled = true; restoreFooter(); }
            }
        }

        private void HistorySelection_Changed(object sender, SelectionChangedEventArgs e)
        {
            var selected = SelectedBackup;
            var targets = new List<object> { "当前稿件（含未保存编辑）" };
            if (selected != null) targets.AddRange(historyList.Items.OfType<BackupEntry>().Where(x => x != selected));
            compareTarget.ItemsSource = targets;
            compareTarget.SelectedIndex = 0;
            ClearComparison();
        }

        private void ClearComparison()
        {
            comparison = null;
            restoredFile = null;
            beforeText.Inlines.Clear();
            afterText.Inlines.Clear();
            historyDiff.Visibility = Visibility.Collapsed;
            historyList.Visibility = Visibility.Visible;
            historyTitle.Text = "恢复时间线";
            historyFolder.Content = "打开备份目录";
            compareBackup.Content = "比较差异";
            var selected = SelectedBackup;
            previewBody.Clear();
            historyPreview.Visibility = Visibility.Collapsed;
            previewBackup.Content = "预览正文";
            previewBackup.IsEnabled = compareBackup.IsEnabled = restoreBackup.IsEnabled = selected != null;
            historyTarget.Visibility = selected == null ? Visibility.Collapsed : Visibility.Visible;
            historyStatus.Text = selected == null ? "" : selected.Kind == "旧版备份" ?
                "旧版副本按文件名匹配，缺少原始校验信息，请先比较。" :
                $"共 {historyList.Items.Count} 份备份 · 恢复时将另存为新稿。";
        }

        private async void PreviewBackup_Click(object sender, RoutedEventArgs e) => await PreviewBackupAsync();

        internal async Task PreviewBackupAsync()
        {
            if (historyPreview.Visibility == Visibility.Visible) { ClearComparison(); return; }
            var selected = SelectedBackup;
            if (selected == null) return;
            await TimelineWork("正在读取备份正文…", (doc, token) =>
                Task.Run(() => PackageReader.VersionText(selected.Read(token), token), token), ShowPreview);
        }

        internal void ShowPreview(string text)
        {
            ClearComparison();
            historyList.Visibility = Visibility.Collapsed;
            historyPreview.Visibility = Visibility.Visible;
            historyTitle.Text = "正文预览";
            previewLabel.Text = SelectedBackup.ToString();
            previewBody.Text = string.IsNullOrWhiteSpace(text) ? "（正文为空）" : text;
            previewBody.ScrollToHome();
            previewBackup.Content = "返回时间线";
            historyStatus.Text = "预览按接受修订后的文字显示。恢复会保留原有格式、批注和修订。";
        }

        private async void CompareBackup_Click(object sender, RoutedEventArgs e) => await CompareBackupAsync();

        internal async Task CompareBackupAsync()
        {
            if (comparison != null) { ClearComparison(); return; }
            var selected = SelectedBackup;
            if (selected == null) return;
            var target = compareTarget.SelectedItem as BackupEntry;
            await TimelineWork("正在比较正文…", (doc, token) =>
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

        internal void ShowComparison(ManuscriptComparison result)
        {
            ClearComparison();
            comparison = result;
            changeIndex = 0;
            historyTitle.Text = "比较差异";
            historyList.Visibility = historyTarget.Visibility = Visibility.Collapsed;
            historyDiff.Visibility = Visibility.Visible;
            compareBackup.Content = "返回时间线";
            historyStatus.Text = "仅比较当时的可见正文，按接受修订后的文字显示。恢复对象为上方所选备份。";
            RenderChange();
        }

        private void MoveChange_Click(object sender, RoutedEventArgs e)
        {
            if (comparison == null) return;
            changeIndex += sender == nextChange ? 1 : -1;
            RenderChange();
        }

        private void RenderChange()
        {
            int count = comparison.Changes.Count;
            previousChange.IsEnabled = changeIndex > 0;
            nextChange.IsEnabled = changeIndex + 1 < count;
            changeCount.Text = count > 0 ? $"{changeIndex + 1} / {count} 处" : comparison.Complete ? "正文一致" : "未完整比较";
            var row = count > 0 ? comparison.Changes[changeIndex] : null;
            beforeLabel.Text = "所选备份 · " + SelectedBackup + Paragraph(row?.LeftNumber);
            afterLabel.Text = "比较对象 · " + compareTarget.SelectedItem + Paragraph(row?.RightNumber);
            changeScroll.ScrollToTop();
            if (row == null)
            {
                beforeText.Text = comparison.Complete ? "可见正文相同。格式、图像、批注、页眉和页脚仍可能不同。" : comparison.Summary;
                afterText.Text = "";
                return;
            }
            row.Highlights(out var left, out var right);
            RenderSide(beforeText, row.Left, left, true);
            RenderSide(afterText, row.Right, right, false);
        }

        private static string Paragraph(int? number) => number > 0 ? $" · 第 {number} 段" : "";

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
                await TimelineWork("正在校验并恢复副本…", (doc, token) => Task.Run(() =>
                {
                    selected.Restore(original, destination, token);
                    return destination;
                }, token), path =>
                {
                    restoredFile = path;
                    historyStatus.Text = "已恢复为 " + Path.GetFileName(path) + "。原稿未改动。";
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
                PackageReader.ValidateLocal(file);
                Process.Start(new ProcessStartInfo("explorer.exe", "/select,\"" + file + "\"") { UseShellExecute = true });
            }
            catch (Exception) { historyStatus.Text = "无法打开所选文件的位置，请刷新时间线。"; }
        }
    }
}

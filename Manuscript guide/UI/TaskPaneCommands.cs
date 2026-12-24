using System;
using System.Diagnostics;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Media.Imaging;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void OnReviewRequested(ReviewCommand command)
        {
            Dispatcher.Invoke(async () =>
            {
                try { await RunReviewCommandAsync(command); }
                catch (OperationCanceledException) { }
                catch (Exception ex)
                {
                    ShowNotice("操作未完成。\n" + ex.Message, "ManuCheck", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            });
        }

        private void ShowReviewPanel()
        {
            Visibility = Visibility.Visible;
            if (displayedReview == null)
            {
                ShowPanel("overview");
                return;
            }
            ShowPanel("active");
            txtTitleText.Text = currentModuleType == "all" ? "全文校对" :
                DiagnosticModuleRegistry.GetDisplayName(currentModuleType);
        }

        internal async Task RunReviewCommandAsync(ReviewCommand command)
        {
            if (command == ReviewCommand.Cancel) { CancelCurrentOperation_Click(null, null); return; }
            if (currentOperationCancellation != null) return;
            if (command == ReviewCommand.ExportSettings) { ExportSettings_Click(null, null); return; }
            if (command == ReviewCommand.Backups) { OpenCurrentBackupDirectory(); return; }
            ShowReviewPanel();
            switch (command)
            {
                case ReviewCommand.Panel: return;
                case ReviewCommand.Backup:
                    await CreateManualBackupAsync();
                    return;
                case ReviewCommand.Rescan:
                    if (!btnRescan.IsEnabled) return;
                    ShowPanel("active");
                    txtTitleText.Text = currentModuleType == "all" ? "全文校对" : DiagnosticModuleRegistry.GetDisplayName(currentModuleType);
                    await RunScanAsync(currentModuleType, true);
                    return;
            }
            if (displayedReview == null || !IsResultForDocument(GetActiveDocument()))
            {
                ShowToast("请先检测当前文档。");
                return;
            }
            switch (command)
            {
                case ReviewCommand.Previous: MoveToFinding(-1); break;
                case ReviewCommand.Next: MoveToFinding(1); break;
                case ReviewCommand.Export:
                    if (btnExportReview.IsEnabled) ExportReview_Click(null, null);
                    break;
                case ReviewCommand.RestoreIgnored: RestoreIgnored_Click(null, null); break;
                case ReviewCommand.AutoOnly:
                    cmbIssueState.SelectedIndex = SelectedReviewFilter == ReviewFilter.Automatic
                        ? (int)ReviewFilter.All : (int)ReviewFilter.Automatic;
                    break;
                case ReviewCommand.FixVisible:
                    if (btnFixAllModule.IsEnabled) await FixCurrentIssuesAsync(false);
                    break;
            }
        }

        private void MoveToFinding(int step)
        {
            int count = itemsIssueList.Items.Count;
            if (count == 0) { ShowToast("当前筛选没有匹配结果。"); return; }
            int index = itemsIssueList.SelectedIndex;
            index = index < 0 ? (step > 0 ? 0 : count - 1) : (index + step + count) % count;
            itemsIssueList.SelectedIndex = index;
            var item = (IssueItem)itemsIssueList.Items[index];
            itemsIssueList.ScrollIntoView(item);
            JumpToIssue(item);
        }

        private void RememberBackup(Word.Document doc, string path)
        {
            lastBackupIdentity = GetDocumentIdentitySafe(doc);
            lastBackupFile = path;
            btnOpenBackup.Tag = path;
            btnOpenBackup.ToolTip = path;
            btnOpenBackup.Visibility = Visibility.Visible;
        }

        private async Task CreateManualBackupAsync()
        {
            Word.Document doc = GetActiveDocument();
            if (doc == null) { ShowToast("请先打开要备份的文档。"); return; }
            CancellationTokenSource operation = null;
            try
            {
                operation = await BeginOperationAsync(doc);
                progressAudit.IsIndeterminate = true;
                txtFooterStatus.Text = "正在创建文档副本…";
                await YieldToWordUiAsync(operation.Token);
                EnsureOperationDocumentIsActive(doc, operation.Token);
                string path = await DocumentBackupService.CreateManualAsync(doc, operation.Token);
                EnsureOperationDocumentIsActive(doc, operation.Token);
                RememberBackup(doc, path);
                txtFooterStatus.Text = "已单独保存副本，原稿未被改写。";
                ShowToast("备份完成。可从「备份目录」查看。");
            }
            catch (OperationCanceledException) { txtFooterStatus.Text = "已停止备份。"; }
            catch (Exception error)
            {
                txtFooterStatus.Text = "未能完成手动备份。";
                ShowNotice(error.Message, "备份未完成", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            finally { EndOperation(operation); }
        }

        private void OpenCurrentBackupDirectory()
        {
            var doc = GetActiveDocument();
            string directory = DocumentBackupService.RecoveryDirectory;
            if (doc != null && !string.IsNullOrEmpty(lastBackupFile) &&
                string.Equals(lastBackupIdentity, GetDocumentIdentitySafe(doc), StringComparison.OrdinalIgnoreCase))
                directory = Path.GetDirectoryName(lastBackupFile);
            else if (doc != null)
            {
                string path = doc.FullName;
                if (!DocumentBackupService.IsCloudPath(path) && Path.IsPathRooted(path))
                    directory = Path.GetDirectoryName(path);
            }
            if (directory == DocumentBackupService.RecoveryDirectory) Directory.CreateDirectory(directory);
            if (string.IsNullOrEmpty(directory) || !Directory.Exists(directory))
                throw new DirectoryNotFoundException("当前备份目录不可用。");
            Process.Start(new ProcessStartInfo { FileName = directory, UseShellExecute = true });
        }

        private readonly Stack<IssueItem> ignoredSuggestions = new Stack<IssueItem>();

        private void GoHome_Click(object sender, RoutedEventArgs e)
        {
            if (currentOperationCancellation == null) ShowPanel("overview");
        }

        private void Search_KeyDown(object sender, KeyEventArgs e)
        {
            if (currentOperationCancellation != null || displayedReview == null || e.IsRepeat) return;
            if (e.Key == Key.Escape && txtIssueFilter.Text.Length > 0)
            {
                txtIssueFilter.Clear();
                e.Handled = true;
            }
            else if (e.Key == Key.Enter && (Keyboard.Modifiers == ModifierKeys.None || Keyboard.Modifiers == ModifierKeys.Shift))
            {
                MoveToFinding(Keyboard.Modifiers == ModifierKeys.Shift ? -1 : 1);
                e.Handled = true;
            }
        }

        private void BackToReview_Click(object sender, RoutedEventArgs e) => ShowReviewPanel();

        private void RestoreIgnored_Click(object sender, RoutedEventArgs e)
        {
            if (currentOperationCancellation != null || ignoredSuggestions.Count == 0 ||
                !IsResultForDocument(GetActiveDocument())) return;
            var item = ignoredSuggestions.Pop();
            item.IsIgnored = false;
            RefreshReview();
            if (displayedReview.Visible.Contains(item)) itemsIssueList.ScrollIntoView(item);
            ShowToast("已恢复上一条忽略的建议。");
        }

        private sealed class RuleOption
        {
            public string Id { get; set; }
            public string Label { get; set; }
            public override string ToString() => Label;
        }

        private string SelectedRuleId => (cmbIssueRule.SelectedItem as RuleOption)?.Id;

        private void RebuildRuleChoices(bool preserveFilter)
        {
            var previous = preserveFilter ? cmbIssueRule.SelectedItem as RuleOption : null;
            var options = currentIssues.Where(i => i != null && !string.IsNullOrEmpty(i.RuleId))
                .GroupBy(i => i.RuleId).OrderByDescending(g => g.Count()).ThenBy(g => g.Key, StringComparer.Ordinal)
                .Select(g => new RuleOption { Id = g.Key, Label = (g.First().RuleTitle ?? g.Key) + "  ·  " + g.Count() }).ToList();
            options.Insert(0, new RuleOption { Label = "全部规则" });
            // A rule disappearing after rescan must not silently broaden the next repair.
            if (previous?.Id != null && !options.Any(item => item.Id == previous.Id))
                options.Add(new RuleOption { Id = previous.Id, Label = (DiagnosticRuleRegistry.FindByKey(previous.Id)?.Title ?? previous.Id) + "  ·  0" });
            updatingFilter = true;
            try
            {
                cmbIssueRule.ItemsSource = options;
                cmbIssueRule.SelectedIndex = options.FindIndex(item => item.Id == previous?.Id);
            }
            finally { updatingFilter = false; }
        }

        private void ResetFilters_Click(object sender, RoutedEventArgs e)
        {
            if (currentOperationCancellation != null) return;
            updatingFilter = true;
            try { txtIssueFilter.Clear(); cmbIssueState.SelectedIndex = 0; cmbIssueRule.SelectedIndex = 0; }
            finally { updatingFilter = false; }
            UpdateFilterHint();
            RefreshReview();
        }

        private void AddHomeTile(string module, string title, string command, string hint)
        {
            var bitmap = new BitmapImage();
            using (var image = RibbonIcons.Create(command, 32))
            using (var buffer = new MemoryStream())
            {
                image.Save(buffer, System.Drawing.Imaging.ImageFormat.Png);
                buffer.Position = 0;
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.StreamSource = buffer;
                bitmap.EndInit();
                bitmap.Freeze();
            }
            var line = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            line.Children.Add(new Image { Source = bitmap, Width = 22, Height = 22,
                Margin = new Thickness(0, 0, 8, 0), Stretch = System.Windows.Media.Stretch.Uniform });
            line.Children.Add(new TextBlock { Text = title, VerticalAlignment = VerticalAlignment.Center,
                FontWeight = FontWeights.Medium, FontSize = 12 });
            var button = new Button { Tag = module, ToolTip = hint, Content = line,
                Style = (Style)FindResource("HomeTile") };
            button.Click += StartOverviewScan_Click;
            moduleGrid.Children.Add(button);
        }

        private void BuildHomePanel()
        {
            AddHomeTile("data", "数值单位", "btnData", "单位空格、数字范围、科学计数法");
            AddHomeTile("sub", "角标改写", "btnSub", "元素化学式、变量下标、单位幂次");
            AddHomeTile("ital", "变量斜体", "btnItal", "区分变量、函数和正体短语");
            AddHomeTile("cap", "大小写", "btnCap", "缩写、大小写一致性与交叉引用");
            AddHomeTile("punc", "标点空格", "btnPunc", "中英文标点、特殊符号和空格");
            AddHomeTile("dash", "横线混排", "btnDash", "检查连字符、短横线和混排间距");
            AddHomeTile("word", "语病措辞", "btnWord", "核对常见英文措辞和冗余表达");
            AddHomeTile("keyword", "关键词标记", "btnKeyword", "按词查找、统计和标记正文");
        }

        private void StartOverviewScan_Click(object sender, RoutedEventArgs e)
        {
            if (currentOperationCancellation != null) return;
            string module = (sender as Button)?.Tag as string;
            if (module == "all") OnFullScanRequested();
            else if (module == "backup") OnReviewRequested(ReviewCommand.Backup);
            else if (module == "backups") OnReviewRequested(ReviewCommand.Backups);
            else if (module == "settings") OnOpenSettingsRequested();
            else if (module == "keyword" || DiagnosticModuleRegistry.Find(module) != null) OnScanTriggered(module);
        }
    }
}

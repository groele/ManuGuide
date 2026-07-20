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
    /// <summary>
    /// Interaction logic for TaskPaneWPFControl.xaml
    /// </summary>
    public partial class TaskPaneWPFControl : UserControl
    {
        private string currentModuleType = "";
        private List<IssueItem> currentIssues = new List<IssueItem>();
        private RadioButton radUseNativeSubscript;
        private RadioButton radUseUnicodeSubscript;
        private readonly List<CheckBox> ruleCheckBoxes = new List<CheckBox>();
        private bool isLoadingSettings;
        private const int MaxKeywordWordMarkers = 500;
        private const int MaxKeywordTextMatches = 20000;
        private CancellationTokenSource currentOperationCancellation;
        private DocumentSnapshot currentSnapshot;
        private Word.Document currentSnapshotDocument;

        public TaskPaneWPFControl()
        {
            InitializeComponent();

            // Register global event handlers from Ribbon or settings changes
            EventBus.ScanTriggered += OnScanTriggered;
            EventBus.FullScanRequested += OnFullScanRequested;
            EventBus.FullFixRequested += OnFullFixRequested;
            EventBus.ClearHighlightsRequested += OnClearHighlightsRequested;
            EventBus.OpenSettingsRequested += OnOpenSettingsRequested;
            EventBus.SettingsChanged += OnSettingsChanged;

            // Load settings into UI on startup
            LoadSettingsToUI();
        }

        private void OnScanTriggered(string moduleType)
        {
            this.Dispatcher.Invoke(() =>
            {
                this.Visibility = Visibility.Visible;
                if (moduleType == "keyword")
                {
                    ShowPanel("keyword");
                }
                else
                {
                    ShowPanel("active");
                    txtTitleText.Text = "专项检测 - " + DiagnosticModuleRegistry.GetDisplayName(moduleType);
                    txtTitleIcon.Text = DiagnosticModuleRegistry.GetIcon(moduleType);

                    // Execute actual scan
                    RunActiveScan(moduleType);
                }
            });
        }

        private void OnClearHighlightsRequested(string moduleType)
        {
            this.Dispatcher.Invoke(async () =>
            {
                CancellationTokenSource operation = BeginOperation();
                try
                {
                    Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;
                    await ShadingManager.ClearPluginTracesAsync(
                        doc,
                        moduleType,
                        operation.Token,
                        recoverOrphanShading: true);

                    if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(moduleType, currentModuleType, StringComparison.OrdinalIgnoreCase))
                    {
                        currentIssues.Clear();
                        currentSnapshot = null;
                        currentSnapshotDocument = null;
                        itemsIssueList.ItemsSource = null;
                        txtErrCount.Text = "0";
                        txtFooterStatus.Text = "插件标记、留痕与书签已全部清除；旧版本遗留审阅项也会一并移除。";
                        ShowPanel("overview");
                    }

                    ShowToast("插件生成的所有审阅痕迹已清除！");
                }
                catch (OperationCanceledException)
                {
                    txtFooterStatus.Text = "清除标记已取消。";
                }
                catch (Exception ex)
                {
                    MessageBox.Show("清除标记时发生错误：" + ex.Message, "提示", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
                finally
                {
                    EndOperation(operation);
                }
            });
        }

        private void OnFullScanRequested()
        {
            this.Dispatcher.Invoke(async () =>
            {
                this.Visibility = Visibility.Visible;
                ShowPanel("active");
                txtTitleText.Text = "一键检测 - 全部专项";
                txtTitleIcon.Text = "⚙️";
                await RunFullScanAsync();
            });
        }

        private void OnFullFixRequested()
        {
            this.Dispatcher.Invoke(async () =>
            {
                this.Visibility = Visibility.Visible;
                ShowPanel("active");
                txtTitleText.Text = "一键修复 - 全部专项";
                txtTitleIcon.Text = "⚙️";

                if (await RunFullScanAsync())
                {
                    await FixCurrentIssuesAsync(true);
                }
            });
        }

        private void OnOpenSettingsRequested()
        {
            this.Dispatcher.Invoke(() =>
            {
                this.Visibility = Visibility.Visible;
                LoadSettingsToUI();
                ShowPanel("rules");
            });
        }

        private void OnSettingsChanged()
        {
            ScanResultCache.Invalidate();
            this.Dispatcher.Invoke(() =>
            {
                if (!string.IsNullOrEmpty(currentModuleType) && currentModuleType != "keyword" && currentModuleType != "rules")
                {
                    PopulateModuleConfigPanel(currentModuleType);
                }
            });
        }

        private async void RunActiveScan(string moduleType)
        {
            CancellationTokenSource operation = null;
            currentModuleType = moduleType;
            currentIssues.Clear();
            currentSnapshot = null;
            currentSnapshotDocument = null;
            itemsIssueList.ItemsSource = null;
            txtErrCount.Text = "0";
            emptyScanState.Visibility = Visibility.Collapsed;

            txtFooterStatus.Text = "正在准备构建快照并进行后台扫描...";
            progressAudit.Value = 5;

            Word.Document doc = null;
            try
            {
                doc = Globals.ThisAddIn.Application.ActiveDocument;
            }
            catch (Exception)
            {
                txtFooterStatus.Text = "获取文档错误";
                MessageBox.Show("未找到活动 Word 文档，请确保已打开 Word 并在正文中工作！", "错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (doc == null) return;

            operation = BeginOperation();
            CancellationToken cancellationToken = operation.Token;

            try
            {
                // Clear only this module's old physical traces in cooperative batches.
                await ShadingManager.ClearModuleShadingAsync(doc, moduleType, cancellationToken);

                var progress = new Progress<int>(value =>
                {
                    progressAudit.Value = value;
                    if (value < 100)
                    {
                        txtFooterStatus.Text = $"正在扫描正文... ({value}%)";
                    }
                });
                ScanResult result = await ScannerOrchestrator.ScanAsync(
                    doc, moduleType, progress, cancellationToken);

                currentSnapshot = result.Snapshot;
                currentSnapshotDocument = doc;
                currentIssues = result.Issues;

                itemsIssueList.ItemsSource = currentIssues;
                txtErrCount.Text = currentIssues.Count.ToString();
                emptyScanState.Visibility = currentIssues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

                progressAudit.Value = 100;
                txtFooterStatus.Text = $"扫描完成，共发现 {currentIssues.Count} 处建议。结果采用虚拟标记；点击卡片即可定位。快照 {result.SnapshotDuration.TotalMilliseconds:F0} ms，规则 {result.ScanDuration.TotalMilliseconds:F0} ms。";

                PopulateModuleConfigPanel(moduleType);
                ShowToast($"“{DiagnosticModuleRegistry.GetDisplayName(moduleType)}”扫描完成！");
            }
            catch (OperationCanceledException)
            {
                txtFooterStatus.Text = "扫描已取消，Word 可继续正常编辑。";
            }
            catch (Exception ex)
            {
                txtFooterStatus.Text = "扫描失败";
                MessageBox.Show("扫描发生错误：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                EndOperation(operation);
            }
        }

        private async Task<bool> RunFullScanAsync()
        {
            CancellationTokenSource operation = null;
            currentModuleType = "all";
            currentIssues.Clear();
            currentSnapshot = null;
            currentSnapshotDocument = null;
            itemsIssueList.ItemsSource = null;
            txtErrCount.Text = "0";
            emptyScanState.Visibility = Visibility.Collapsed;

            txtFooterStatus.Text = "正在准备构建快照并进行一键检测...";
            progressAudit.Value = 5;

            Word.Document doc = null;
            try
            {
                doc = Globals.ThisAddIn.Application.ActiveDocument;
            }
            catch (Exception)
            {
                txtFooterStatus.Text = "获取文档错误";
                MessageBox.Show("未找到活动 Word 文档，请确保已打开 Word 并在正文中工作！", "错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }

            if (doc == null) return false;

            operation = BeginOperation();
            CancellationToken cancellationToken = operation.Token;

            try
            {
                // One pass for every diagnostic marker, instead of seven full
                // bookmark enumerations (one per module).
                await ShadingManager.ClearPluginTracesAsync(doc, "all", cancellationToken);

                var progress = new Progress<int>(value =>
                {
                    progressAudit.Value = value;
                    if (value < 100)
                    {
                        txtFooterStatus.Text = $"正在进行一键检测... ({value}%)";
                    }
                });
                ScanResult result = await ScannerOrchestrator.ScanAsync(
                    doc, "all", progress, cancellationToken);

                currentSnapshot = result.Snapshot;
                currentSnapshotDocument = doc;
                currentIssues = result.Issues;

                itemsIssueList.ItemsSource = currentIssues;
                txtErrCount.Text = currentIssues.Count.ToString();
                emptyScanState.Visibility = currentIssues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

                progressAudit.Value = 100;
                txtFooterStatus.Text = $"一键检测完成，共发现 {currentIssues.Count} 处建议。结果采用虚拟标记；点击卡片即可定位。快照 {result.SnapshotDuration.TotalMilliseconds:F0} ms，规则 {result.ScanDuration.TotalMilliseconds:F0} ms。";
                PopulateModuleConfigPanel("all");
                ShowToast($"一键检测完成，共发现 {currentIssues.Count} 处建议！");
                return true;
            }
            catch (OperationCanceledException)
            {
                txtFooterStatus.Text = "一键检测已取消，未继续创建 Word 标记。";
                return false;
            }
            catch (Exception ex)
            {
                txtFooterStatus.Text = "一键检测失败";
                MessageBox.Show("一键检测发生错误：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
            finally
            {
                EndOperation(operation);
            }
        }

        private void PopulateModuleConfigPanel(string moduleType)
        {
            panelModuleRules.Children.Clear();
            var settings = SettingsManager.Current;

            if (moduleType == "sub")
            {
                var tb = new TextBlock
                {
                    Text = settings.UseNativeSubscript ? "优先使用 Word 原生角标排版 (保留 ASCII)" : "当前使用 Unicode 物理角标替换",
                    FontSize = 10,
                    Foreground = new SolidColorBrush(settings.UseNativeSubscript ? Color.FromRgb(16, 124, 65) : Color.FromRgb(216, 124, 0)),
                    Margin = new Thickness(0, 0, 0, 4),
                    TextWrapping = TextWrapping.Wrap
                };
                panelModuleRules.Children.Add(tb);
            }
            else if (moduleType == "cap")
            {
                var tb = new TextBlock
                {
                    Text = $"多数派比例阈值 {settings.CasingRatioThreshold}% | 缩写最大滞后 {settings.MaxAcronymLagCharacters} 字符",
                    FontSize = 10,
                    Foreground = new SolidColorBrush(Color.FromRgb(96, 94, 92)),
                    Margin = new Thickness(0, 0, 0, 4)
                };
                panelModuleRules.Children.Add(tb);
            }
            else
            {
                var tb = new TextBlock
                {
                    Text = moduleType == "all" ? DiagnosticModuleRegistry.GetFullScanDescription() : "规则运行状态：正常激活",
                    FontSize = 10,
                    Foreground = new SolidColorBrush(Color.FromRgb(96, 94, 92))
                };
                panelModuleRules.Children.Add(tb);
            }
        }

        private void ShowPanel(string panelName)
        {
            panelOverview.Visibility = Visibility.Collapsed;
            panelActiveScan.Visibility = Visibility.Collapsed;
            panelKeyword.Visibility = Visibility.Collapsed;
            panelRules.Visibility = Visibility.Collapsed;

            switch (panelName)
            {
                case "overview":
                    panelOverview.Visibility = Visibility.Visible;
                    txtTitleText.Text = "排版助手 - 专项检查通道";
                    txtTitleIcon.Text = "⚙️";
                    break;
                case "active":
                    panelActiveScan.Visibility = Visibility.Visible;
                    break;
                case "keyword":
                    panelKeyword.Visibility = Visibility.Visible;
                    txtTitleText.Text = "快捷检索 - 关键词标记";
                    txtTitleIcon.Text = "🔍";
                    break;
                case "rules":
                    panelRules.Visibility = Visibility.Visible;
                    txtTitleText.Text = "排版助手 - 高级设置";
                    txtTitleIcon.Text = "⚙️";
                    break;
            }
        }

        private void ClosePane_Click(object sender, RoutedEventArgs e)
        {
            currentOperationCancellation?.Cancel();
            try
            {
                if (Globals.ThisAddIn.CustomPane != null)
                {
                    Globals.ThisAddIn.CustomPane.Visible = false;
                    return;
                }
            }
            catch (Exception)
            {
            }

            this.Visibility = Visibility.Collapsed;
        }

        private void GotoSettings_Click(object sender, RoutedEventArgs e)
        {
            ShowPanel("rules");
        }

        private void AcceptIssue_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);
            if (issue == null) return;

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;

            try
            {
                if (!EnsureIssueBookmark(doc, issue))
                {
                    MessageBox.Show("文档内容已发生变化，无法安全定位该问题，请重新扫描。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                Action<Word.Range> customFormatAction = CorrectionActionResolver.Resolve(issue, doc);
                bool success = CorrectionTracker.Instance.ExecuteCorrection(doc, issueId, issue.Type, issue.RecommendFix, customFormatAction);
                if (!success)
                {
                    MessageBox.Show("该问题的 Word 定位书签已失效，请重新扫描后再应用修改。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                issue.IsFixed = true;
                AdjustIssueOffsetsAfterMutation(issue, (issue.RecommendFix ?? string.Empty).Length - (issue.End - issue.Start));
                currentSnapshot = null;
                currentSnapshotDocument = null;
                UpdatePendingCount();
                ShowToast("已应用修改，并保留淡色底纹留痕。");
            }
            catch (Exception ex)
            {
                MessageBox.Show("应用修改失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void IgnoreIssue_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;
            IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);

            try
            {
                string bookmarkName = issue == null
                    ? CorrectionTracker.Instance.FindBookmarkName(doc, issueId)
                    : CorrectionTracker.CreateBookmarkName(issueId, issue.Type);
                if (doc.Bookmarks.Exists(bookmarkName))
                {
                    Word.Range r = doc.Bookmarks[bookmarkName].Range;
                    r.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
                    doc.Bookmarks[bookmarkName].Delete();
                }
            }
            catch (Exception) { }

            if (issue != null)
            {
                issue.IsIgnored = true;
            }
            UpdatePendingCount();
        }

        private void UndoIssue_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;

            try
            {
                IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);
                string moduleType = issue != null ? issue.Type : currentModuleType;
                bool success = CorrectionTracker.Instance.ExecuteUndo(doc, issueId, moduleType);
                if (success)
                {
                    if (issue != null)
                    {
                        issue.IsFixed = false;
                    }

                    UpdatePendingCount();
                    ShowToast("成功撤销改写，底纹高亮已恢复。");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("撤销失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async void FixAllModule_Click(object sender, RoutedEventArgs e)
        {
            await FixCurrentIssuesAsync(false);
        }

        private async Task FixCurrentIssuesAsync(bool isFullFix)
        {
            if (currentIssues == null || currentIssues.Count == 0) return;

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;
            if (currentSnapshot == null || !IsSnapshotForDocument(doc))
            {
                MessageBox.Show("当前问题快照已失效，请重新扫描后再执行批量修复。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            CancellationTokenSource operation = BeginOperation();
            CancellationToken cancellationToken = operation.Token;

            try
            {
                if (SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix"))
                {
                    BackupDocument(doc);
                }

                int fixedCount = 0;
                var sortedIssues = MutationPlan.BuildDescending(currentIssues);
                const int batchSize = 10;
                using (DocumentScanContext.Begin(doc, currentSnapshot))
                {
                    for (int batchStart = 0; batchStart < sortedIssues.Count; batchStart += batchSize)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        int batchEnd = Math.Min(batchStart + batchSize, sortedIssues.Count);
                        RunWithWordUiPaused(() =>
                        {
                            for (int i = batchStart; i < batchEnd; i++)
                            {
                                IssueItem issue = sortedIssues[i];
                                if (issue.IsFixed || issue.IsIgnored || CorrectionTracker.Instance.CanUndo(issue.IssueId)) continue;

                                try
                                {
                                    if (!EnsureIssueBookmarkWithinCurrentContext(doc, issue)) continue;
                                    Action<Word.Range> customFormatAction = CorrectionActionResolver.Resolve(issue, doc);
                                    if (CorrectionTracker.Instance.ExecuteCorrection(doc, issue.IssueId, issue.Type, issue.RecommendFix, customFormatAction))
                                    {
                                        issue.IsFixed = true;
                                        fixedCount++;
                                    }
                                }
                                catch
                                {
                                }
                            }
                        });

                        txtFooterStatus.Text = $"正在分批修复... ({Math.Min(batchEnd, sortedIssues.Count)}/{sortedIssues.Count})";
                        await Task.Yield();
                    }
                }

                currentSnapshot = null;
                currentSnapshotDocument = null;
                UpdatePendingCount();
                string scope = isFullFix ? "全部专项" : "本模块";
                txtFooterStatus.Text = $"{scope}一键修复成功！共修复 {fixedCount} 处排版问题。底纹已转为淡色留痕。";
                ShowToast($"{scope}一键修复完成，共处理 {fixedCount} 处！");
            }
            catch (OperationCanceledException)
            {
                currentSnapshot = null;
                currentSnapshotDocument = null;
                txtFooterStatus.Text = "批量修复已取消；已完成的批次保留，可通过各问题卡片撤销。";
            }
            finally
            {
                EndOperation(operation);
            }
        }

        private void UpdatePendingCount()
        {
            int pending = 0;
            foreach (var issue in currentIssues)
            {
                if (!issue.IsFixed && !issue.IsIgnored)
                {
                    pending++;
                }
            }

            txtErrCount.Text = pending.ToString();
        }

        private void BackupDocument(Word.Document doc)
        {
            try
            {
                string path = doc.FullName;
                if (File.Exists(path))
                {
                    string dir = Path.GetDirectoryName(path);
                    string name = Path.GetFileNameWithoutExtension(path);
                    string ext = Path.GetExtension(path);
                    string backupPath = Path.Combine(dir, $"{name}_backup_{DateTime.Now:yyyyMMddHHmmss}{ext}");
                    File.Copy(path, backupPath, true);
                }
            }
            catch (Exception) { }
        }

        private void ToggleCardState(Button btn, bool isCorrected)
        {
            Grid parentGrid = FindParent<Grid>(btn);
            if (parentGrid != null)
            {
                StackPanel normal = parentGrid.FindName("panelNormalState") as StackPanel;
                StackPanel corrected = parentGrid.FindName("panelCorrectedState") as StackPanel;
                if (normal != null && corrected != null)
                {
                    normal.Visibility = isCorrected ? Visibility.Collapsed : Visibility.Visible;
                    corrected.Visibility = isCorrected ? Visibility.Visible : Visibility.Collapsed;
                }
            }
        }

        private string BuildScanStatusText(ScannerStatsSnapshot stats, int issueCount)
        {
            if (stats == null)
            {
                return $"发现 {issueCount} 处排版建议。";
            }

            return stats.ToStatusText(issueCount);
        }

        private void IssueCard_MouseLeftButtonUp(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            DependencyObject source = e.OriginalSource as DependencyObject;
            if (source != null && FindParent<Button>(source) != null)
            {
                return;
            }

            FrameworkElement element = sender as FrameworkElement;
            IssueItem issue = element == null ? null : element.DataContext as IssueItem;
            if (issue == null)
            {
                return;
            }

            JumpToIssue(issue);
            e.Handled = true;
        }

        private void JumpToIssue(IssueItem issue)
        {
            try
            {
                Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;
                Word.Range range = null;

                string bookmarkName = CorrectionTracker.CreateBookmarkName(issue.IssueId, issue.Type);
                if (!string.IsNullOrEmpty(bookmarkName) && doc.Bookmarks.Exists(bookmarkName))
                {
                    range = doc.Bookmarks[bookmarkName].Range;
                }
                else if (issue.Start >= 0 && issue.End > issue.Start && issue.End <= doc.Content.End)
                {
                    if (currentSnapshot != null && IsSnapshotForDocument(doc))
                    {
                        using (DocumentScanContext.Begin(doc, currentSnapshot))
                        {
                            range = DocumentScanContext.CreateRangeFromTextSpan(doc, issue.Start, issue.End - issue.Start, issue.OriginalText);
                        }
                    }
                    else
                    {
                        range = DocumentScanContext.CreateRangeFromTextSpan(doc, issue.Start, issue.End - issue.Start, issue.OriginalText);
                    }
                }

                if (range == null)
                {
                    ShowToast("原文定位已失效，请重新扫描。");
                    return;
                }

                range.Select();
                Globals.ThisAddIn.Application.Activate();
                ShowToast("已跳转到原文位置。");
            }
            catch
            {
                ShowToast("原文定位已失效，请重新扫描。");
            }
        }

        private bool EnsureIssueBookmark(Word.Document doc, IssueItem issue)
        {
            string bookmarkName = CorrectionTracker.CreateBookmarkName(issue.IssueId, issue.Type);
            if (doc.Bookmarks.Exists(bookmarkName))
            {
                return true;
            }

            if (currentSnapshot != null && IsSnapshotForDocument(doc))
            {
                using (DocumentScanContext.Begin(doc, currentSnapshot))
                {
                    return EnsureIssueBookmarkWithinCurrentContext(doc, issue);
                }
            }

            return EnsureIssueBookmarkWithinCurrentContext(doc, issue);
        }

        private bool EnsureIssueBookmarkWithinCurrentContext(Word.Document doc, IssueItem issue)
        {
            Word.Range range = DocumentScanContext.CreateRangeFromTextSpan(
                doc,
                issue.Start,
                issue.End - issue.Start,
                issue.OriginalText);
            if (range == null)
            {
                return false;
            }

            return !string.IsNullOrEmpty(CorrectionTracker.Instance.CreateBookmark(
                doc,
                issue.IssueId,
                range,
                issue.Type));
        }

        private void AdjustIssueOffsetsAfterMutation(IssueItem changedIssue, int delta)
        {
            int originalEnd = changedIssue.End;
            changedIssue.End = changedIssue.Start + (changedIssue.RecommendFix ?? string.Empty).Length;
            if (delta == 0)
            {
                return;
            }

            foreach (IssueItem issue in currentIssues)
            {
                if (ReferenceEquals(issue, changedIssue) || issue.IsFixed || issue.IsIgnored)
                {
                    continue;
                }

                if (issue.Start >= originalEnd)
                {
                    issue.Start += delta;
                    issue.End += delta;
                }
                else if (issue.End > changedIssue.Start)
                {
                    // An overlapping diagnosis was based on text that has just
                    // changed and is no longer safe to apply automatically.
                    issue.IsIgnored = true;
                }
            }
        }

        private bool IsSnapshotForDocument(Word.Document doc)
        {
            if (doc == null || currentSnapshotDocument == null)
            {
                return false;
            }

            if (ReferenceEquals(currentSnapshotDocument, doc))
            {
                return true;
            }

            try
            {
                return string.Equals(
                    currentSnapshotDocument.FullName,
                    doc.FullName,
                    StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private T FindParent<T>(DependencyObject child) where T : DependencyObject
        {
            if (child == null)
            {
                return null;
            }

            DependencyObject parent = VisualTreeHelper.GetParent(child);
            while (parent != null && !(parent is T))
            {
                parent = VisualTreeHelper.GetParent(parent);
            }
            return parent as T;
        }

        private T FindChild<T>(DependencyObject parent, string childName) where T : DependencyObject
        {
            if (parent == null) return null;

            int childrenCount = VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T tChild && (string.IsNullOrEmpty(childName) || (child is FrameworkElement fe && fe.Name == childName)))
                {
                    return tChild;
                }

                T childOfChild = FindChild<T>(child, childName);
                if (childOfChild != null)
                    return childOfChild;
            }
            return null;
        }

        private void StartKeywordSearch_Click(object sender, RoutedEventArgs e)
        {
            string keywords = txtKeywordInput.Text;
            if (string.IsNullOrEmpty(keywords))
            {
                MessageBox.Show("请先输入查找关键词！", "提示", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            bool caseSensitive = chkCaseSensitive.IsChecked == true;
            bool wholeWord = chkWholeWord.IsChecked == true;

            string colorHex = "#FFFF33"; // Yellow
            if (radColorGreen.IsChecked == true) colorHex = "#5CFF5C";
            if (radColorCyan.IsChecked == true) colorHex = "#00E5E5";
            if (radColorPink.IsChecked == true) colorHex = "#FF66FF";
            SettingsManager.Current.Colors["keyword"] = colorHex;

            Word.Document doc = null;
            try
            {
                doc = Globals.ThisAddIn.Application.ActiveDocument;
            }
            catch (Exception)
            {
                MessageBox.Show("获取当前 Word 文档失败。", "错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (doc == null) return;

            try
            {
                RunWithWordUiPaused(() =>
                {
                    bool useLegacyWordFind = false;
                    if (!useLegacyWordFind)
                    {
                        RunKeywordSearchOptimized(doc, keywords, caseSensitive, wholeWord, colorHex);
                    }
                    else
                    {
                        int count = 0;
                    using (DocumentScanContext.Begin(doc))
                    {
                        ProtectedRangeService.RefreshProtectedMarkers(doc);

                        ShadingManager.ClearModuleShading(doc, "keyword");

                        string[] words = keywords.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                        foreach (var rawWord in words)
                        {
                            string w = rawWord.Trim();
                            if (string.IsNullOrEmpty(w)) continue;

                            Word.Range range = doc.Content;
                            Word.Find find = range.Find;
                            find.ClearFormatting();
                            find.Text = w;
                            find.MatchCase = caseSensitive;
                            find.MatchWholeWord = wholeWord;
                            find.Forward = true;
                            find.Wrap = Word.WdFindWrap.wdFindStop;

                            while (find.Execute())
                            {
                                if (ProtectedRangeService.IsRangeProtected(range))
                                {
                                    int skipStart = range.End;
                                    if (skipStart >= doc.Content.End)
                                    {
                                        break;
                                    }

                                    range.SetRange(skipStart, doc.Content.End);
                                    find = range.Find;
                                    find.ClearFormatting();
                                    find.Text = w;
                                    find.MatchCase = caseSensitive;
                                    find.MatchWholeWord = wholeWord;
                                    find.Forward = true;
                                    find.Wrap = Word.WdFindWrap.wdFindStop;
                                    continue;
                                }

                                string issueId = Guid.NewGuid().ToString();
                                CorrectionTracker.Instance.CreateBookmark(doc, issueId, range, "keyword");
                                ShadingManager.ApplyActiveShading(range, "keyword");
                                count++;

                                int nextStart = range.End;
                                if (nextStart >= doc.Content.End)
                                {
                                    break;
                                }

                                range.SetRange(nextStart, doc.Content.End);
                                find = range.Find;
                                find.ClearFormatting();
                                find.Text = w;
                                find.MatchCase = caseSensitive;
                                find.MatchWholeWord = wholeWord;
                                find.Forward = true;
                                find.Wrap = Word.WdFindWrap.wdFindStop;
                            }
                        }
                    }

                    boxSearchStats.Visibility = Visibility.Visible;
                    txtSearchStatsResult.Text = $"共查找到并标记了 {count} 处匹配的关键词。";
                    ShowToast($"查找标记完成，共找到 {count} 处！");
                    }
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show("关键词查找标记发生错误：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void RunKeywordSearchByTextIndex(Word.Document doc, string keywords, bool caseSensitive, bool wholeWord, string colorHex)
        {
            int count = 0;
            Dictionary<string, int> foundByTerm = new Dictionary<string, int>(StringComparer.Ordinal);

            using (DocumentScanContext.Begin(doc))
            {
                ProtectedRangeService.RefreshProtectedMarkers(doc);
                ShadingManager.ClearModuleShading(doc, "keyword");

                string searchableText = DocumentScanContext.GetText(doc);
                string[] words = ParseKeywordTerms(keywords);
                StringComparison comparison = caseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;

                foreach (string rawWord in words)
                {
                    string word = rawWord.Trim();
                    if (string.IsNullOrEmpty(word))
                    {
                        continue;
                    }

                    int index = 0;
                    while (index < searchableText.Length)
                    {
                        int matchIndex = searchableText.IndexOf(word, index, comparison);
                        if (matchIndex < 0)
                        {
                            break;
                        }

                        int nextIndex = matchIndex + Math.Max(1, word.Length);
                        if (wholeWord && !IsKeywordBoundaryMatch(searchableText, matchIndex, word.Length))
                        {
                            index = nextIndex;
                            continue;
                        }

                        string matchedText = searchableText.Substring(matchIndex, word.Length);
                        Word.Range range = DocumentScanContext.CreateRangeFromTextSpan(doc, matchIndex, word.Length, matchedText);
                        if (range != null)
                        {
                            string issueId = Guid.NewGuid().ToString();
                            CorrectionTracker.Instance.CreateBookmark(doc, issueId, range, "keyword");
                            ShadingManager.ApplyActiveShading(range, "keyword");
                            count++;

                            if (!foundByTerm.ContainsKey(word))
                            {
                                foundByTerm[word] = 0;
                            }
                            foundByTerm[word]++;
                        }

                        index = nextIndex;
                    }
                }
            }

            boxSearchStats.Visibility = Visibility.Visible;
            txtSearchStatsResult.Text = BuildKeywordStatsText(count, foundByTerm);
            ShowToast($"查找标记完成，共找到 {count} 处。");
        }

        private void RunKeywordSearchOptimized(Word.Document doc, string keywords, bool caseSensitive, bool wholeWord, string colorHex)
        {
            int totalCount = 0;
            int markedCount = 0;
            Dictionary<string, int> foundByTerm = new Dictionary<string, int>(StringComparer.Ordinal);

            using (DocumentScanContext.Begin(doc))
            {
                ProtectedRangeService.RefreshProtectedMarkers(doc);
                ShadingManager.ClearModuleShading(doc, "keyword");

                string searchableText = DocumentScanContext.GetText(doc);
                var matcher = KeywordAhoCorasickMatcher.Build(ParseKeywordTermsFast(keywords), caseSensitive);

                foreach (KeywordMatch match in matcher.FindMatches(searchableText))
                {
                    if (wholeWord && !IsKeywordBoundaryMatch(searchableText, match.Start, match.Length))
                    {
                        continue;
                    }

                    totalCount++;
                    if (!foundByTerm.ContainsKey(match.Term))
                    {
                        foundByTerm[match.Term] = 0;
                    }
                    foundByTerm[match.Term]++;

                    if (markedCount < MaxKeywordWordMarkers)
                    {
                        string matchedText = searchableText.Substring(match.Start, match.Length);
                        Word.Range range = DocumentScanContext.CreateRangeFromTextSpan(doc, match.Start, match.Length, matchedText);
                        if (range != null)
                        {
                            string issueId = Guid.NewGuid().ToString();
                            if (!string.IsNullOrEmpty(CorrectionTracker.Instance.CreateBookmark(
                                doc,
                                issueId,
                                range,
                                "keyword")))
                            {
                                ShadingManager.ApplyActiveShading(range, "keyword");
                                markedCount++;
                            }
                        }
                    }

                    if (totalCount >= MaxKeywordTextMatches)
                    {
                        break;
                    }
                }
            }

            boxSearchStats.Visibility = Visibility.Visible;
            txtSearchStatsResult.Text = BuildKeywordStatsText(totalCount, markedCount, foundByTerm);
            ShowToast($"关键词检索完成：找到 {totalCount} 处，已标记 {markedCount} 处。");
        }

        private sealed class KeywordMatch
        {
            public int Start { get; set; }
            public int Length { get; set; }
            public string Term { get; set; }
        }

        private sealed class KeywordAhoCorasickMatcher
        {
            private readonly KeywordNode root;
            private readonly bool caseSensitive;

            private KeywordAhoCorasickMatcher(KeywordNode root, bool caseSensitive)
            {
                this.root = root;
                this.caseSensitive = caseSensitive;
            }

            public static KeywordAhoCorasickMatcher Build(IEnumerable<string> terms, bool caseSensitive)
            {
                KeywordNode root = new KeywordNode();
                HashSet<string> seen = new HashSet<string>(caseSensitive ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);

                foreach (string rawTerm in terms)
                {
                    string term = (rawTerm ?? string.Empty).Trim();
                    if (term.Length == 0 || !seen.Add(term))
                    {
                        continue;
                    }

                    KeywordNode node = root;
                    foreach (char rawChar in term)
                    {
                        char c = Normalize(rawChar, caseSensitive);
                        if (!node.Next.TryGetValue(c, out KeywordNode next))
                        {
                            next = new KeywordNode();
                            node.Next[c] = next;
                        }
                        node = next;
                    }

                    node.Outputs.Add(new KeywordOutput { Term = term, Length = term.Length });
                }

                Queue<KeywordNode> queue = new Queue<KeywordNode>();
                foreach (KeywordNode child in root.Next.Values)
                {
                    child.Fail = root;
                    queue.Enqueue(child);
                }

                while (queue.Count > 0)
                {
                    KeywordNode current = queue.Dequeue();
                    foreach (var edge in current.Next)
                    {
                        char c = edge.Key;
                        KeywordNode target = edge.Value;
                        KeywordNode fallback = current.Fail;

                        while (fallback != null && fallback != root && !fallback.Next.ContainsKey(c))
                        {
                            fallback = fallback.Fail;
                        }

                        if (fallback != null && fallback.Next.TryGetValue(c, out KeywordNode failTarget) && failTarget != target)
                        {
                            target.Fail = failTarget;
                        }
                        else
                        {
                            target.Fail = root;
                        }

                        foreach (KeywordOutput output in target.Fail.Outputs)
                        {
                            target.Outputs.Add(output);
                        }

                        queue.Enqueue(target);
                    }
                }

                return new KeywordAhoCorasickMatcher(root, caseSensitive);
            }

            public IEnumerable<KeywordMatch> FindMatches(string text)
            {
                if (string.IsNullOrEmpty(text))
                {
                    yield break;
                }

                KeywordNode node = root;
                for (int i = 0; i < text.Length; i++)
                {
                    char c = Normalize(text[i], caseSensitive);
                    while (node != root && !node.Next.ContainsKey(c))
                    {
                        node = node.Fail ?? root;
                    }

                    if (node.Next.TryGetValue(c, out KeywordNode next))
                    {
                        node = next;
                    }

                    foreach (KeywordOutput output in node.Outputs)
                    {
                        yield return new KeywordMatch
                        {
                            Start = i - output.Length + 1,
                            Length = output.Length,
                            Term = output.Term
                        };
                    }
                }
            }

            private static char Normalize(char c, bool caseSensitive)
            {
                return caseSensitive ? c : char.ToUpperInvariant(c);
            }
        }

        private sealed class KeywordNode
        {
            public Dictionary<char, KeywordNode> Next { get; } = new Dictionary<char, KeywordNode>();
            public KeywordNode Fail { get; set; }
            public List<KeywordOutput> Outputs { get; } = new List<KeywordOutput>();
        }

        private sealed class KeywordOutput
        {
            public string Term { get; set; }
            public int Length { get; set; }
        }

        private static string[] ParseKeywordTermsFast(string keywords)
        {
            return (keywords ?? string.Empty).Split(
                new[] { ',', '\uFF0C', ';', '\uFF1B', '\r', '\n' },
                StringSplitOptions.RemoveEmptyEntries);
        }

        private static string[] ParseKeywordTerms(string keywords)
        {
            return (keywords ?? string.Empty).Split(
                new[] { ',', '，', ';', '；', '\r', '\n' },
                StringSplitOptions.RemoveEmptyEntries);
        }

        private static bool IsKeywordBoundaryMatch(string text, int start, int length)
        {
            int end = start + length;
            bool leftOk = start <= 0 || !IsKeywordWordChar(text[start - 1]);
            bool rightOk = end >= text.Length || !IsKeywordWordChar(text[end]);
            return leftOk && rightOk;
        }

        private static bool IsKeywordWordChar(char c)
        {
            return char.IsLetterOrDigit(c) || c == '_' || c == '-';
        }

        private static string BuildKeywordStatsText(int totalCount, Dictionary<string, int> foundByTerm)
        {
            if (foundByTerm == null || foundByTerm.Count == 0)
            {
                return $"共查找到并标记了 {totalCount} 处匹配的关键词。";
            }

            var parts = new List<string>();
            foreach (var item in foundByTerm)
            {
                parts.Add(item.Key + " " + item.Value + "处");
            }

            return $"共查找到并标记了 {totalCount} 处匹配的关键词：" + string.Join("；", parts);
        }

        private static string BuildKeywordStatsText(int totalCount, int markedCount, Dictionary<string, int> foundByTerm)
        {
            string baseText = BuildKeywordStatsText(totalCount, foundByTerm);
            if (markedCount >= totalCount)
            {
                return baseText;
            }

            return baseText + $" 为避免大文档卡顿，本次只写入前 {markedCount} 处 Word 高亮；完整命中数已在统计中保留。";
        }

        private void LoadSettingsToUI()
        {
            isLoadingSettings = true;
            try
            {
                var settings = SettingsManager.Current;
                SyncLegacySettingsFromRuleToggles(settings);

                txtWhitelistCasing.Text = settings.WhitelistCasing;
                txtWhitelistAcronyms.Text = settings.WhitelistAcronyms;

                sldCasingRatio.Value = settings.CasingRatioThreshold;
                txtCasingRatioVal.Text = settings.CasingRatioThreshold + "%";

                txtAcronymLag.Text = settings.MaxAcronymLagCharacters.ToString();

                // Load Colors
                var colors = settings.Colors;
                if (colors != null)
                {
                    if (colors.ContainsKey("punc")) { txtColorPunc.Text = colors["punc"]; SetColorPreview(rectColorPunc, colors["punc"]); }
                    if (colors.ContainsKey("cap")) { txtColorCap.Text = colors["cap"]; SetColorPreview(rectColorCap, colors["cap"]); }
                    if (colors.ContainsKey("dash")) { txtColorDash.Text = colors["dash"]; SetColorPreview(rectColorDash, colors["dash"]); }
                    if (colors.ContainsKey("data")) { txtColorData.Text = colors["data"]; SetColorPreview(rectColorData, colors["data"]); }
                    if (colors.ContainsKey("ital")) { txtColorItal.Text = colors["ital"]; SetColorPreview(rectColorItal, colors["ital"]); }
                    if (colors.ContainsKey("sub")) { txtColorSub.Text = colors["sub"]; SetColorPreview(rectColorSub, colors["sub"]); }
                    if (colors.ContainsKey("word")) { txtColorWord.Text = colors["word"]; SetColorPreview(rectColorWord, colors["word"]); }
                    if (colors.ContainsKey("keyword")) { txtColorKeyword.Text = colors["keyword"]; SetColorPreview(rectColorKeyword, colors["keyword"]); }
                }

                BuildRuleTogglePanel(settings);
            }
            finally
            {
                isLoadingSettings = false;
            }
        }

        private void SaveSettings_Click(object sender, RoutedEventArgs e)
        {
            var settings = SettingsManager.Current;

            settings.UseNativeSubscript = radUseNativeSubscript == null || radUseNativeSubscript.IsChecked == true;

            settings.WhitelistCasing = txtWhitelistCasing.Text;
            settings.WhitelistAcronyms = txtWhitelistAcronyms.Text;

            settings.CasingRatioThreshold = (int)sldCasingRatio.Value;

            if (int.TryParse(txtAcronymLag.Text, out int lag))
            {
                settings.MaxAcronymLagCharacters = lag;
            }

            // Save Colors
            if (settings.Colors == null) settings.Colors = new Dictionary<string, string>();
            settings.Colors["punc"] = txtColorPunc.Text;
            settings.Colors["cap"] = txtColorCap.Text;
            settings.Colors["dash"] = txtColorDash.Text;
            settings.Colors["data"] = txtColorData.Text;
            settings.Colors["ital"] = txtColorItal.Text;
            settings.Colors["sub"] = txtColorSub.Text;
            settings.Colors["word"] = txtColorWord.Text;
            settings.Colors["keyword"] = txtColorKeyword.Text;

            SaveRuleTogglePanel(settings);
            SyncLegacySettingsFromRuleToggles(settings);

            SettingsManager.Save();
            ShowToast("系统高级设置已保存并应用。");

            // Automatically switch back to the active scan panel or full scan panel and re-run scan
            if (!string.IsNullOrEmpty(currentModuleType))
            {
                if (currentModuleType == "all")
                {
                    OnFullScanRequested();
                }
                else if (currentModuleType != "keyword" && currentModuleType != "rules")
                {
                    ShowPanel("active");
                    txtTitleText.Text = "专项检测 - " + DiagnosticModuleRegistry.GetDisplayName(currentModuleType);
                    txtTitleIcon.Text = DiagnosticModuleRegistry.GetIcon(currentModuleType);
                    RunActiveScan(currentModuleType);
                }
                else
                {
                    ShowPanel("overview");
                }
            }
            else
            {
                ShowPanel("overview");
            }
        }

        private void BuildRuleTogglePanel(PluginSettings settings)
        {
            ruleCheckBoxes.Clear();
            if (panelRuleToggles == null)
            {
                return;
            }

            panelRuleToggles.Children.Clear();
            AddRuleGroup("global", "全局设置", true, settings);

            foreach (DiagnosticModule module in DiagnosticModuleRegistry.AllModules)
            {
                AddRuleGroup(module.ModuleType, module.DisplayName, module.ModuleType == "sub", settings);
            }
        }

        private void AddRuleGroup(string moduleType, string displayName, bool isExpanded, PluginSettings settings)
        {
            Expander expander = new Expander
            {
                Header = displayName,
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Foreground = new SolidColorBrush(Color.FromRgb(50, 49, 48)),
                Margin = new Thickness(0, 0, 0, 8),
                IsExpanded = isExpanded
            };

            StackPanel ruleStack = new StackPanel
            {
                Margin = new Thickness(8, 8, 0, 2)
            };

            if (moduleType == "sub")
            {
                AddSubscriptOutputModeControls(ruleStack, settings);
            }

            foreach (DiagnosticRuleDefinition rule in DiagnosticRuleRegistry.GetRulesForModule(moduleType))
            {
                Border row = new Border
                {
                    Background = new SolidColorBrush(Color.FromRgb(250, 250, 250)),
                    BorderBrush = new SolidColorBrush(Color.FromRgb(237, 235, 233)),
                    BorderThickness = new Thickness(1),
                    CornerRadius = new CornerRadius(4),
                    Padding = new Thickness(10, 8, 10, 8),
                    Margin = new Thickness(0, 0, 0, 8)
                };

                StackPanel rowStack = new StackPanel();
                CheckBox checkBox = new CheckBox
                {
                    Content = rule.Title,
                    Tag = rule.Key,
                    IsChecked = GetRuleEnabled(settings, rule),
                    FontSize = 11,
                    FontWeight = FontWeights.SemiBold,
                    Foreground = new SolidColorBrush(Color.FromRgb(50, 49, 48)),
                    ToolTip = rule.Description,
                    Margin = new Thickness(0, 0, 0, 4)
                };
                ruleCheckBoxes.Add(checkBox);

                TextBlock description = new TextBlock
                {
                    Text = rule.Description,
                    FontSize = 10,
                    Foreground = new SolidColorBrush(Color.FromRgb(96, 94, 92)),
                    TextWrapping = TextWrapping.Wrap,
                    LineHeight = 15,
                    Margin = new Thickness(22, 0, 0, 0)
                };

                rowStack.Children.Add(checkBox);
                rowStack.Children.Add(description);
                row.Child = rowStack;
                ruleStack.Children.Add(row);
            }

            expander.Content = ruleStack;
            panelRuleToggles.Children.Add(expander);
        }

        private void AddSubscriptOutputModeControls(StackPanel ruleStack, PluginSettings settings)
        {
            Border row = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(250, 250, 250)),
                BorderBrush = new SolidColorBrush(Color.FromRgb(237, 235, 233)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(10, 9, 10, 9),
                Margin = new Thickness(0, 0, 0, 8)
            };

            StackPanel stack = new StackPanel();
            TextBlock title = new TextBlock
            {
                Text = "正文角标输出方式",
                FontSize = 11,
                FontWeight = FontWeights.SemiBold,
                Foreground = new SolidColorBrush(Color.FromRgb(50, 49, 48)),
                Margin = new Thickness(0, 0, 0, 7)
            };

            radUseNativeSubscript = new RadioButton
            {
                GroupName = "SubscriptOutputMode",
                Content = "Word 原生角标",
                IsChecked = settings.UseNativeSubscript,
                FontSize = 11,
                FontWeight = FontWeights.SemiBold,
                Foreground = new SolidColorBrush(Color.FromRgb(216, 124, 0)),
                Margin = new Thickness(0, 0, 0, 5),
                ToolTip = "默认模式。正文保留普通数字字符，并通过 Word Font.Subscript 或 Font.Superscript 显示为角标，适合正式论文排版。"
            };

            radUseNativeSubscript.Checked += SubscriptOutputMode_Checked;

            TextBlock nativeDescription = new TextBlock
            {
                Text = "保留 WSe2、cm-3 等普通文本字符；修复时通过 Word 原生字体属性显示下标或上标。",
                FontSize = 10,
                Foreground = new SolidColorBrush(Color.FromRgb(96, 94, 92)),
                TextWrapping = TextWrapping.Wrap,
                LineHeight = 15,
                Margin = new Thickness(22, 0, 0, 7)
            };

            radUseUnicodeSubscript = new RadioButton
            {
                GroupName = "SubscriptOutputMode",
                Content = "Unicode 角标字符",
                IsChecked = !settings.UseNativeSubscript,
                FontSize = 11,
                Foreground = new SolidColorBrush(Color.FromRgb(96, 94, 92)),
                Margin = new Thickness(0, 0, 0, 5),
                ToolTip = "纯文本兼容模式。修复时直接输出 ¹、²、³、₂、₃ 等特殊 Unicode 角标字符。"
            };

            radUseUnicodeSubscript.Checked += SubscriptOutputMode_Checked;

            TextBlock unicodeDescription = new TextBlock
            {
                Text = "直接写入 Unicode 角标字符，仅建议在纯文本兼容或无法保留 Word 字体属性的场景中使用。",
                FontSize = 10,
                Foreground = new SolidColorBrush(Color.FromRgb(96, 94, 92)),
                TextWrapping = TextWrapping.Wrap,
                LineHeight = 15,
                Margin = new Thickness(22, 0, 0, 0)
            };

            stack.Children.Add(title);
            stack.Children.Add(radUseNativeSubscript);
            stack.Children.Add(nativeDescription);
            stack.Children.Add(radUseUnicodeSubscript);
            stack.Children.Add(unicodeDescription);
            row.Child = stack;
            ruleStack.Children.Add(row);
        }

        private void SubscriptOutputMode_Checked(object sender, RoutedEventArgs e)
        {
            if (isLoadingSettings || radUseNativeSubscript == null || radUseUnicodeSubscript == null)
            {
                return;
            }

            var settings = SettingsManager.Current;
            bool useNative = radUseNativeSubscript.IsChecked == true;
            if (settings.UseNativeSubscript == useNative)
            {
                return;
            }

            settings.UseNativeSubscript = useNative;
            SettingsManager.Save();
            PopulateModuleConfigPanel(string.IsNullOrEmpty(currentModuleType) ? "sub" : currentModuleType);
            ShowToast(useNative ? "角标类型已切换为 Word 原生角标。" : "角标类型已切换为 Unicode 角标字符。");
        }

        private bool GetRuleEnabled(PluginSettings settings, DiagnosticRuleDefinition rule)
        {
            if (settings.EnabledRules == null)
            {
                settings.EnabledRules = new Dictionary<string, bool>();
            }

            if (!settings.EnabledRules.ContainsKey(rule.Key))
            {
                settings.EnabledRules[rule.Key] = rule.DefaultEnabled;
            }

            return settings.EnabledRules[rule.Key];
        }

        private void SaveRuleTogglePanel(PluginSettings settings)
        {
            if (settings.EnabledRules == null)
            {
                settings.EnabledRules = new Dictionary<string, bool>();
            }

            foreach (var checkBox in ruleCheckBoxes)
            {
                if (checkBox.Tag is string key)
                {
                    settings.EnabledRules[key] = checkBox.IsChecked == true;
                }
            }
        }

        private void SaveRuleTogglePanelRecursive(DependencyObject parent, PluginSettings settings)
        {
            if (parent == null)
            {
                return;
            }

            foreach (object logicalChild in LogicalTreeHelper.GetChildren(parent))
            {
                DependencyObject child = logicalChild as DependencyObject;
                if (child == null)
                {
                    continue;
                }

                CheckBox checkBox = child as CheckBox;
                if (checkBox != null && checkBox.Tag is string key)
                {
                    settings.EnabledRules[key] = checkBox.IsChecked == true;
                }

                SaveRuleTogglePanelRecursive(child, settings);
            }
        }

        private void SyncLegacySettingsFromRuleToggles(PluginSettings settings)
        {
            if (settings.EnabledRules == null)
            {
                return;
            }

            settings.PreserveUserHighlights = GetStoredRuleEnabled(settings, "global.preserve_user_highlights", settings.PreserveUserHighlights);
            settings.AutoBackup = GetStoredRuleEnabled(settings, "global.auto_backup_before_bulk_fix", settings.AutoBackup);
            settings.UnifyGreekMu = GetStoredRuleEnabled(settings, "punc.greek_mu_encoding", settings.UnifyGreekMu);
            settings.EquationPunctuation =
                GetStoredRuleEnabled(settings, "punc.equation_spacing", settings.EquationPunctuation) ||
                GetStoredRuleEnabled(settings, "punc.equation_terminal_punctuation", settings.EquationPunctuation);
            settings.CrossRefCapitalization = GetStoredRuleEnabled(settings, "cap.crossref_capitalization", settings.CrossRefCapitalization);
            settings.VariableLock = GetStoredRuleEnabled(settings, "cap.physical_variable_casing_lock", settings.VariableLock);
            settings.DetectExistingItalics = GetStoredRuleEnabled(settings, "ital.existing_italics_review", settings.DetectExistingItalics);
            settings.EnableElementSubscriptConversion = GetStoredRuleEnabled(settings, "sub.element_formula_subscript", settings.EnableElementSubscriptConversion);
        }

        private bool GetStoredRuleEnabled(PluginSettings settings, string key, bool fallback)
        {
            if (settings.EnabledRules != null && settings.EnabledRules.ContainsKey(key))
            {
                return settings.EnabledRules[key];
            }

            return fallback;
        }

        private void SeedRuleTogglesFromLegacySettings(PluginSettings settings)
        {
            if (settings.EnabledRules == null)
            {
                settings.EnabledRules = new Dictionary<string, bool>();
            }

            settings.EnabledRules["global.filter_references_and_citations"] = true;
            settings.EnabledRules["global.skip_latex_formula_regions"] = true;
            settings.EnabledRules["global.mark_skipped_formula_regions"] = false;
            settings.EnabledRules["global.preserve_user_highlights"] = settings.PreserveUserHighlights;
            settings.EnabledRules["global.auto_backup_before_bulk_fix"] = settings.AutoBackup;
            settings.EnabledRules["punc.greek_mu_encoding"] = settings.UnifyGreekMu;
            settings.EnabledRules["punc.equation_spacing"] = settings.EquationPunctuation;
            settings.EnabledRules["punc.equation_terminal_punctuation"] = settings.EquationPunctuation;
            settings.EnabledRules["cap.crossref_capitalization"] = settings.CrossRefCapitalization;
            settings.EnabledRules["cap.physical_variable_casing_lock"] = settings.VariableLock;
            settings.EnabledRules["ital.existing_italics_review"] = settings.DetectExistingItalics;
            settings.EnabledRules["sub.element_formula_subscript"] = settings.EnableElementSubscriptConversion;
        }

        private void SldCasingRatio_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
        {
            if (txtCasingRatioVal != null)
            {
                txtCasingRatioVal.Text = (int)sldCasingRatio.Value + "%";
            }
        }

        private void ExportSettings_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "JSON Files (*.json)|*.json",
                DefaultExt = "json",
                FileName = "manuscript_settings.json"
            };

            if (sfd.ShowDialog() == true)
            {
                try
                {
                    var settings = SettingsManager.Current;
                    var serializer = new System.Web.Script.Serialization.JavaScriptSerializer();
                    string json = serializer.Serialize(settings);
                    File.WriteAllText(sfd.FileName, json);
                    ShowToast("配置成功导出。");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("导出失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void ImportSettings_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog
            {
                Filter = "JSON Files (*.json)|*.json",
                DefaultExt = "json"
            };

            if (ofd.ShowDialog() == true)
            {
                try
                {
                    string json = File.ReadAllText(ofd.FileName);
                    var serializer = new System.Web.Script.Serialization.JavaScriptSerializer();
                    PluginSettings settings = serializer.Deserialize<PluginSettings>(json);
                    if (settings != null)
                    {
                        var current = SettingsManager.Current;
                        current.UseNativeSubscript = settings.UseNativeSubscript;
                        current.EnableElementSubscriptConversion = settings.EnableElementSubscriptConversion;
                        current.UnifyGreekMu = settings.UnifyGreekMu;
                        current.PreserveUserHighlights = settings.PreserveUserHighlights;
                        current.EquationPunctuation = settings.EquationPunctuation;
                        current.CrossRefCapitalization = settings.CrossRefCapitalization;
                        current.AutoBackup = settings.AutoBackup;
                        current.VariableLock = settings.VariableLock;
                        current.DetectExistingItalics = settings.DetectExistingItalics;
                        current.WhitelistCasing = settings.WhitelistCasing;
                        current.WhitelistAcronyms = settings.WhitelistAcronyms;
                        current.CasingRatioThreshold = settings.CasingRatioThreshold;
                        current.MaxAcronymLagCharacters = settings.MaxAcronymLagCharacters;
                        if (settings.Colors != null)
                        {
                            current.Colors = settings.Colors;
                        }
                        if (settings.EnabledRules != null)
                        {
                            current.EnabledRules = new Dictionary<string, bool>(settings.EnabledRules);
                        }
                        else
                        {
                            SeedRuleTogglesFromLegacySettings(current);
                        }

                        SettingsManager.Save();
                        LoadSettingsToUI();
                        ShowToast("配置成功导入并应用！");
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("导入失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void RectColor_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            Border rect = sender as Border;
            if (rect == null) return;
            string key = rect.Tag as string;
            if (string.IsNullOrEmpty(key)) return;

            TextBox txt = FindName("txtColor" + char.ToUpper(key[0]) + key.Substring(1)) as TextBox;
            if (txt == null) return;

            using (var dialog = new System.Windows.Forms.ColorDialog())
            {
                try
                {
                    var color = (Color)ColorConverter.ConvertFromString(txt.Text);
                    dialog.Color = System.Drawing.Color.FromArgb(color.R, color.G, color.B);
                }
                catch { }

                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    string hex = string.Format("#{0:X2}{1:X2}{2:X2}", dialog.Color.R, dialog.Color.G, dialog.Color.B);
                    txt.Text = hex;
                    rect.Background = new SolidColorBrush(Color.FromRgb(dialog.Color.R, dialog.Color.G, dialog.Color.B));
                }
            }
        }

        private void ColorTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            TextBox txt = sender as TextBox;
            if (txt == null) return;
            string key = txt.Tag as string;
            if (string.IsNullOrEmpty(key)) return;

            Border rect = FindName("rectColor" + char.ToUpper(key[0]) + key.Substring(1)) as Border;
            if (rect == null) return;

            try
            {
                string hex = txt.Text;
                if (!string.IsNullOrEmpty(hex) && hex.StartsWith("#") && hex.Length == 7)
                {
                    var color = (Color)ColorConverter.ConvertFromString(hex);
                    rect.Background = new SolidColorBrush(color);
                }
            }
            catch { }
        }

        private void SetColorPreview(Border border, string hex)
        {
            try
            {
                if (border == null || string.IsNullOrEmpty(hex)) return;
                var color = (Color)ColorConverter.ConvertFromString(hex);
                border.Background = new SolidColorBrush(color);
            }
            catch { }
        }

        private void RunWithWordUiPaused(Action action)
        {
            Word.Application app = Globals.ThisAddIn.Application;
            bool originalScreenUpdating = app.ScreenUpdating;

            try
            {
                app.ScreenUpdating = false;
                action();
            }
            finally
            {
                app.ScreenUpdating = originalScreenUpdating;
            }
        }

        private CancellationTokenSource BeginOperation()
        {
            CancellationTokenSource previous = currentOperationCancellation;
            if (previous != null)
            {
                previous.Cancel();
            }

            var next = new CancellationTokenSource();
            currentOperationCancellation = next;
            btnCancelOperation.Visibility = Visibility.Visible;
            btnCancelOperation.IsEnabled = true;
            return next;
        }

        private void EndOperation(CancellationTokenSource operation)
        {
            if (operation == null)
            {
                return;
            }

            if (ReferenceEquals(currentOperationCancellation, operation))
            {
                currentOperationCancellation = null;
                btnCancelOperation.Visibility = Visibility.Collapsed;
            }

            operation.Dispose();
        }

        private void CancelCurrentOperation_Click(object sender, RoutedEventArgs e)
        {
            CancellationTokenSource operation = currentOperationCancellation;
            if (operation == null)
            {
                return;
            }

            btnCancelOperation.IsEnabled = false;
            txtFooterStatus.Text = "正在取消当前操作...";
            operation.Cancel();
        }

        private void ShowToast(string message)
        {
            txtToastMessage.Text = message;
            borderToast.Visibility = Visibility.Visible;

            var timer = new System.Windows.Threading.DispatcherTimer
            {
                Interval = TimeSpan.FromSeconds(3)
            };
            timer.Tick += (s, ev) =>
            {
                borderToast.Visibility = Visibility.Collapsed;
                timer.Stop();
            };
            timer.Start();
        }
    }
}

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Data;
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
        private readonly List<IssueItem> progressiveIssues = new List<IssueItem>();
        private long issueProgressGeneration;
        private RadioButton radUseNativeSubscript;
        private RadioButton radUseUnicodeSubscript;
        private readonly List<CheckBox> ruleCheckBoxes = new List<CheckBox>();
        private bool isLoadingSettings;
        private const int MaxKeywordWordMarkers = 300;
        private const int MaxKeywordTextMatches = 20000;
        private const int MaxKeywordCandidateMatches = 100000;
        private const int MaxKeywordTerms = 2000;
        private const int MaxKeywordTermLength = 256;
        private readonly SemaphoreSlim operationGate = new SemaphoreSlim(1, 1);
        private long latestOperationRequest;
        private CancellationTokenSource currentOperationCancellation;
        private string currentOperationDocumentIdentity;
        private Word.Document currentOperationDocument;
        private bool scanComplete;
        private bool scanTruncated;
        private DocumentSnapshot currentSnapshot;
        private Word.Document currentSnapshotDocument;
        private string currentResultDocumentIdentity;
        private Word.Document currentResultDocument;
        private List<ProtectedTextRange> currentProtectionRanges = new List<ProtectedTextRange>();
        private int currentResultContentStart;
        private bool hasCurrentProtectionSnapshot;
        private ICollectionView currentIssueView;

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

        public void HandleActiveDocumentChanged(Word.Document doc)
        {
            // Capture COM-backed identity while the activation event still owns a
            // live document RCW. The deferred dispatcher callback must not query
            // an object that Word may already have disconnected.
            string activatedIdentity = GetDocumentIdentitySafe(doc);
            Dispatcher.BeginInvoke(new Action(() =>
            {
                bool operationChanged = !string.IsNullOrEmpty(currentOperationDocumentIdentity) &&
                    !AreSameDocument(
                        currentOperationDocument,
                        currentOperationDocumentIdentity,
                        doc,
                        activatedIdentity);
                bool resultChanged = !string.IsNullOrEmpty(currentResultDocumentIdentity) &&
                    !AreSameDocument(
                        currentResultDocument,
                        currentResultDocumentIdentity,
                        doc,
                        activatedIdentity);
                if (!operationChanged && !resultChanged)
                {
                    return;
                }

                if (operationChanged)
                {
                    currentOperationCancellation?.Cancel();
                }
                ClearCurrentDocumentView("已切换文档；原任务已取消，旧扫描结果已从当前视图卸载。");
            }));
        }

        public void HandleDocumentClosing(Word.Document doc)
        {
            string closingIdentity = GetDocumentIdentitySafe(doc);
            DocumentStateManager.InvalidateDocument(doc);
            CorrectionTracker.Instance.Clear(doc);
            ProtectedRangeService.InvalidateCache();
            Dispatcher.BeginInvoke(new Action(() =>
            {
                bool operationClosing = !string.IsNullOrEmpty(currentOperationDocumentIdentity) &&
                    AreSameDocument(
                        currentOperationDocument,
                        currentOperationDocumentIdentity,
                        doc,
                        closingIdentity);
                bool resultClosing = !string.IsNullOrEmpty(currentResultDocumentIdentity) &&
                    AreSameDocument(
                        currentResultDocument,
                        currentResultDocumentIdentity,
                        doc,
                        closingIdentity);
                if (operationClosing)
                {
                    currentOperationCancellation?.Cancel();
                }
                if (operationClosing || resultClosing)
                {
                    ClearCurrentDocumentView("文档已关闭，相关任务、扫描缓存和撤销记录已释放。");
                }
            }));
        }

        public void Shutdown()
        {
            currentOperationCancellation?.Cancel();
            EventBus.ScanTriggered -= OnScanTriggered;
            EventBus.FullScanRequested -= OnFullScanRequested;
            EventBus.FullFixRequested -= OnFullFixRequested;
            EventBus.ClearHighlightsRequested -= OnClearHighlightsRequested;
            EventBus.OpenSettingsRequested -= OnOpenSettingsRequested;
            EventBus.SettingsChanged -= OnSettingsChanged;
            currentIssues.Clear();
            ResetIssueProgress();
            currentSnapshot = null;
            currentSnapshotDocument = null;
            currentResultDocumentIdentity = null;
            currentProtectionRanges.Clear();
            hasCurrentProtectionSnapshot = false;
            currentOperationDocumentIdentity = null;
            currentOperationDocument = null;
            currentResultDocument = null;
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
                CancellationTokenSource operation = null;
                try
                {
                    Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;
                    operation = await BeginOperationAsync(doc);
                    ResetIssueProgress();
                    this.Visibility = Visibility.Visible;
                    if (Globals.ThisAddIn.CustomPane != null) Globals.ThisAddIn.CustomPane.Visible = true;
                    bool recover = SettingsManager.IsRuleEnabled("global", "recover_orphan_shading");
                    txtFooterStatus.Text = recover ? "正在清理插件标记并查找旧版底纹…" : "正在清理插件书签和审阅标记…";
                    progressAudit.IsIndeterminate = true;
                    await YieldToWordUiAsync(operation.Token);
                    try
                    {
                        await ShadingManager.ClearPluginTracesAsync(doc, moduleType, operation.Token, recover);
                    }
                    finally
                    {
                        // Cleanup can mutate a document before a cancellation or a COM failure.
                        DocumentStateManager.InvalidateDocument(doc);
                        if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(currentModuleType, "all", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(moduleType, currentModuleType, StringComparison.OrdinalIgnoreCase))
                            ClearCurrentDocumentView("标记状态已变更，请重新扫描。");
                    }

                    txtFooterStatus.Text = "已完成所选范围的标记清理。";
                    ShowToast(txtFooterStatus.Text);
                }
                catch (OperationCanceledException)
                {
                    txtFooterStatus.Text = "清除标记已取消。";
                }
                catch (Exception ex)
                {
                    txtFooterStatus.Text = "标记清理未全部完成。";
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
            ProtectedRangeService.InvalidateCache();
            DocumentStateManager.InvalidateAll();
            this.Dispatcher.Invoke(() =>
            {
                Interlocked.Increment(ref latestOperationRequest);
                currentOperationCancellation?.Cancel();
                if (currentSnapshot != null || currentIssues.Count > 0 || currentOperationCancellation != null)
                    ClearCurrentDocumentView("设置已变化，请重新扫描。", false);
                if (!string.IsNullOrEmpty(currentModuleType) && currentModuleType != "keyword" && currentModuleType != "rules")
                {
                    PopulateModuleConfigPanel(currentModuleType);
                }
            });
        }

        private async void RunActiveScan(string moduleType)
        {
            await RunScanAsync(moduleType);
        }

        private Task<bool> RunFullScanAsync() => RunScanAsync("all");

        private async Task<bool> RunScanAsync(string moduleType)
        {
            CancellationTokenSource operation = null;
            bool published = false;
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

            try
            {
                operation = await BeginOperationAsync(doc);
                currentModuleType = moduleType;
                scanComplete = false;
                scanTruncated = false;
                currentIssues.Clear();
                long progressGeneration = ResetIssueProgress();
                currentSnapshot = null;
                currentSnapshotDocument = null;
                currentResultDocumentIdentity = null;
                currentResultDocument = null;
                currentProtectionRanges.Clear();
                hasCurrentProtectionSnapshot = false;
                itemsIssueList.ItemsSource = null;
                txtIssueFilter.Text = string.Empty;
                txtErrCount.Text = "0";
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
                        !ReferenceEquals(currentOperationCancellation, operation) ||
                        value < progressAudit.Value) return;
                    progressAudit.Value = value;
                    if (value < 100)
                    {
                        txtFooterStatus.Text = $"{GetScanPhaseText(value, moduleType == "all")} ({value}%)";
                    }
                });
                var issueProgress = CreateIssueProgressReporter(progressGeneration);
                ScanResult result = await ScannerOrchestrator.ScanAsync(
                    doc, moduleType, progress, issueProgress, cancellationToken);
                string markerStatus = await RefreshProtectedMarkersForScanAsync(
                    doc, result, cancellationToken);
                EnsureOperationDocumentIsActive(doc, cancellationToken);

                Interlocked.Increment(ref issueProgressGeneration);
                scanComplete = result.IsComplete;
                scanTruncated = result.WasTruncated;
                currentSnapshot = result.Snapshot;
                currentSnapshotDocument = doc;
                BindResultDocument(doc, result.Snapshot);
                currentIssues = result.Issues;

                BindIssueList();
                txtErrCount.Text = currentIssues.Count.ToString();
                emptyScanState.Visibility = currentIssues.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

                progressAudit.Value = 100;
                published = true;
                bool actionable = result.IsComplete && !result.WasTruncated;
                txtFooterStatus.Text = result.IsComplete
                    ? $"共发现 {currentIssues.Count} 处建议，扫描耗时 {result.TotalDuration.TotalMilliseconds:F0} ms。点击卡片即可定位。"
                    : $"仅完成部分检查。{BuildIncompleteScanSummary(result)}。已显示 {currentIssues.Count} 条建议，自动批量修复已停止。";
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
                txtFooterStatus.Text += markerStatus;
                PopulateModuleConfigPanel(moduleType);
                ShowToast(actionable
                    ? $"{DiagnosticModuleRegistry.GetDisplayName(moduleType)}检测完成，共发现 {currentIssues.Count} 处建议。"
                    : "仅显示部分结果，请查看底部状态。");
                return actionable;
            }
            catch (OperationCanceledException)
            {
                if (operation != null && ReferenceEquals(currentOperationCancellation, operation))
                    txtFooterStatus.Text = "已取消扫描。";
                return false;
            }
            catch (Exception ex)
            {
                txtFooterStatus.Text = "扫描失败";
                MessageBox.Show("扫描发生错误：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
            finally
            {
                if (!published && operation != null && ReferenceEquals(currentOperationCancellation, operation))
                {
                    // Invalidate dispatched batches before releasing the gate to the next request.
                    ResetIssueProgress();
                    itemsIssueList.ItemsSource = null;
                    currentIssueView = null;
                    txtErrCount.Text = "0";
                    progressAudit.Value = 0;
                }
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
            operationFooter.Visibility = panelName == "active" || currentOperationCancellation != null
                ? Visibility.Visible : Visibility.Collapsed;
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
            if (currentOperationCancellation != null) return;
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);
            if (issue == null) return;
            if (!scanComplete)
            {
                ShowToast("本次检测未完整完成，请重新扫描后修改。");
                return;
            }

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;

            try
            {
                if (!IsResultForDocument(doc))
                {
                    MessageBox.Show("该问题属于另一份文档，请在当前文档重新扫描。", "需要重新扫描", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                IssueMetadataService.Enrich(issue);
                if (!issue.CanAutoFix)
                {
                    MessageBox.Show(issue.AutoFixReason + "\n\n请点击问题卡片定位后，在正文中人工修改。", "需要人工确认", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                if (currentSnapshot != null && IsSnapshotForDocument(doc) &&
                    !DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out string snapshotReason))
                {
                    DocumentStateManager.InvalidateDocument(doc);
                    currentSnapshot = null;
                    currentSnapshotDocument = null;
                    scanComplete = false;
                    MessageBox.Show(
                        "扫描后文档已经变化（" + snapshotReason + "），为避免修改错误位置，请重新扫描。",
                        "需要重新扫描",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                    return;
                }

                if (!EnsureIssueBookmark(doc, issue))
                {
                    MessageBox.Show("文档内容已发生变化，无法安全定位该问题，请重新扫描。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                Action<Word.Range> customFormatAction = CorrectionActionResolver.Resolve(issue, doc);
                bool success = CorrectionTracker.Instance.ExecuteCorrection(
                    doc, issueId, issue.Type, issue.RecommendFix, customFormatAction, true);
                if (!success)
                {
                    MessageBox.Show("该问题的 Word 定位书签已失效，请重新扫描后再应用修改。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                issue.IsFixed = true;
                int oldEnd = issue.End;
                int newLength = (issue.RecommendFix ?? string.Empty).Length;
                int delta = newLength - (issue.End - issue.Start);
                AdjustIssueOffsetsAfterMutation(issue, newLength, delta);
                AdjustProtectedRangesAfterMutation(oldEnd, delta);
                DocumentStateManager.InvalidateDocument(doc);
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
            if (currentOperationCancellation != null) return;
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;
            IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);

            if (!IsResultForDocument(doc))
            {
                MessageBox.Show("该问题属于另一份文档，请重新扫描当前文档。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            try
            {
                string bookmarkName = issue == null
                    ? CorrectionTracker.Instance.FindBookmarkName(doc, issueId)
                    : CorrectionTracker.CreateBookmarkName(issueId, issue.Type);
                if (doc.Bookmarks.Exists(bookmarkName))
                {
                    Word.Range r = doc.Bookmarks[bookmarkName].Range;
                    ShadingManager.ClearPluginRangeTrace(r);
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
            if (currentOperationCancellation != null) return;
            Button btn = sender as Button;
            if (btn == null) return;
            string issueId = btn.Tag as string;
            if (string.IsNullOrEmpty(issueId)) return;

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;

            try
            {
                if (!IsResultForDocument(doc))
                {
                    MessageBox.Show("该撤销记录属于另一份文档。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                IssueItem issue = currentIssues.Find(x => x.IssueId == issueId);
                string moduleType = issue != null ? issue.Type : currentModuleType;
                bool protectionPrevalidated = false;
                if (hasCurrentProtectionSnapshot)
                {
                    string bookmarkName = CorrectionTracker.Instance.FindBookmarkName(doc, issueId, moduleType);
                    if (!doc.Bookmarks.Exists(bookmarkName))
                    {
                        MessageBox.Show("撤销定位书签已失效，请重新扫描。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                        return;
                    }

                    Word.Range undoRange = doc.Bookmarks[bookmarkName].Range;
                    if (ProtectedRangeService.IntersectsAnyRange(
                        currentProtectionRanges,
                        undoRange.Start,
                        undoRange.End))
                    {
                        MessageBox.Show("目标位置目前属于受保护区域，已停止撤销。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                        return;
                    }
                    protectionPrevalidated = true;
                }

                bool success = CorrectionTracker.Instance.ExecuteUndo(
                    doc,
                    issueId,
                    moduleType,
                    protectionPrevalidated);
                if (success)
                {
                    if (issue != null)
                    {
                        int oldEnd = issue.End;
                        int originalLength = (issue.OriginalText ?? string.Empty).Length;
                        int delta = originalLength - (issue.End - issue.Start);
                        AdjustIssueOffsetsAfterMutation(issue, originalLength, delta);
                        AdjustProtectedRangesAfterMutation(oldEnd, delta);
                        issue.IsFixed = false;
                    }

                    UpdatePendingCount();
                    DocumentStateManager.InvalidateDocument(doc);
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
            if (currentOperationCancellation != null || currentIssues == null || currentIssues.Count == 0) return;
            if (!scanComplete || scanTruncated)
            {
                ShowToast("检测未完成或结果已截断，请缩小检测范围后再批量修复。");
                return;
            }

            Word.Document doc = Globals.ThisAddIn.Application.ActiveDocument;
            if (!IsResultForDocument(doc) || currentSnapshot == null || !IsSnapshotForDocument(doc))
            {
                MessageBox.Show("当前问题快照已失效，请重新扫描后再执行批量修复。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            if (!DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out string snapshotReason))
            {
                DocumentStateManager.InvalidateDocument(doc);
                currentSnapshot = null;
                currentSnapshotDocument = null;
                scanComplete = false;
                MessageBox.Show(
                    "当前问题快照已经失效（" + snapshotReason + "），为避免错位修改，请重新扫描后再执行批量修复。",
                    "需要重新扫描",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            CancellationTokenSource operation = null;

            try
            {
                operation = await BeginOperationAsync(doc);
                CancellationToken cancellationToken = operation.Token;
                progressAudit.Value = 0;
                string backupPath = null;
                if (SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix"))
                {
                    txtFooterStatus.Text = "正在保存并备份文档…";
                    await YieldToWordUiAsync(cancellationToken);
                    try
                    {
                        backupPath = await BackupDocumentAsync(doc, cancellationToken);
                        EnsureOperationDocumentIsActive(doc, cancellationToken);
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception backupError)
                    {
                        txtFooterStatus.Text = "批量修复已停止：无法建立可靠备份。";
                        MessageBox.Show(
                            "执行批量修复前无法建立可靠备份：" + backupError.Message + "\n\n请先保存文档后重试。",
                            "批量修复已停止",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                        return;
                    }
                }

                // Saving before backup can update fields or document text.
                // Revalidate after the backup boundary and before the first write.
                if (!DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out string postBackupReason))
                {
                    DocumentStateManager.InvalidateDocument(doc);
                    currentSnapshot = null;
                    currentSnapshotDocument = null;
                    scanComplete = false;
                    MessageBox.Show(
                        "建立备份后文档状态发生变化（" + postBackupReason + "），批量修复已停止，请重新扫描。",
                        "需要重新扫描",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                    return;
                }

                int fixedCount = 0;
                int failedCount = 0;
                int skippedCount = 0;
                int manualCount = 0;
                var sortedIssues = MutationPlan.BuildDescending(currentIssues, out int overlapCount);
                const int batchSize = 8;
                int batchEnd = 0;
                using (DocumentScanContext.Begin(doc, currentSnapshot))
                {
                    for (int batchStart = 0; batchStart < sortedIssues.Count; batchStart = batchEnd)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        EnsureOperationDocumentIsActive(doc, cancellationToken);
                        int limit = Math.Min(batchStart + batchSize, sortedIssues.Count);
                        var slice = System.Diagnostics.Stopwatch.StartNew();
                        RunWithWordUiPaused(() =>
                        {
                            bool undoRecordStarted = TryStartUndoRecord("Manuscript Guide 批量修复");
                            try
                            {
                                for (int i = batchStart; i < limit; i++)
                                {
                                    cancellationToken.ThrowIfCancellationRequested();
                                    if (i > batchStart && slice.ElapsedMilliseconds >= 32) break;
                                    batchEnd = i + 1;
                                    IssueItem issue = sortedIssues[i];
                                    IssueMetadataService.Enrich(issue);
                                    if (!issue.CanAutoFix)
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
                                        }
                                        else
                                        {
                                            failedCount++;
                                        }
                                    }
                                    catch
                                    {
                                        failedCount++;
                                    }
                                }
                            }
                            finally
                            {
                                if (undoRecordStarted)
                                {
                                    EndUndoRecord();
                                }
                            }
                        });

                        txtFooterStatus.Text = $"正在分批修复... ({Math.Min(batchEnd, sortedIssues.Count)}/{sortedIssues.Count})";
                        progressAudit.Value = 100.0 * batchEnd / sortedIssues.Count;
                        await YieldToWordUiAsync(cancellationToken);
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
                UpdatePendingCount();
                string scope = isFullFix ? "全部专项" : "本模块";
                txtFooterStatus.Text = $"{scope}批量修复完成：成功 {fixedCount}，人工确认 {manualCount}，跳过 {skippedCount + overlapCount}（其中重叠冲突 {overlapCount}），失败 {failedCount}。" +
                    (string.IsNullOrEmpty(backupPath) ? string.Empty : " 备份：" + backupPath);
                ShowToast($"{scope}一键修复完成，共处理 {fixedCount} 处！");
            }
            catch (OperationCanceledException)
            {
                DocumentStateManager.InvalidateDocument(doc);
                currentSnapshot = null;
                currentSnapshotDocument = null;
                hasCurrentProtectionSnapshot = false;
                scanComplete = false;
                txtFooterStatus.Text = "批量修复已取消，已完成的批次保留。请重新扫描后继续。";
            }
            catch (Exception ex)
            {
                DocumentStateManager.InvalidateDocument(doc);
                currentSnapshot = null;
                currentSnapshotDocument = null;
                hasCurrentProtectionSnapshot = false;
                scanComplete = false;
                txtFooterStatus.Text = "批量修复已停止，请重新扫描。" + ex.Message;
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

        private static async Task<string> BackupDocumentAsync(Word.Document doc, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(doc.Path))
                throw new IOException("当前文档尚未保存到磁盘。");
            string path = doc.FullName;
            if (!await Task.Run(() => File.Exists(path), token))
                throw new IOException("无法访问文档文件。");
            token.ThrowIfCancellationRequested();
            if (!doc.Saved) doc.Save();
            if (!doc.Saved || !string.Equals(doc.FullName, path, StringComparison.OrdinalIgnoreCase))
                throw new IOException("文档尚未保存或保存位置已经变化。");

            // Never transfer a Word object to the file-copy worker.
            string backup = await Task.Run(() =>
            {
                string target = Path.Combine(Path.GetDirectoryName(path),
                    $"{Path.GetFileNameWithoutExtension(path)}_backup_{DateTime.Now:yyyyMMddHHmmssfff}{Path.GetExtension(path)}");
                File.Copy(path, target, false);
                long size = new FileInfo(target).Length;
                if (size == 0 || size != new FileInfo(path).Length)
                    throw new IOException("备份文件未通过长度检查。");
                return target;
            }, token);
            token.ThrowIfCancellationRequested();
            if (!doc.Saved || !string.Equals(doc.FullName, path, StringComparison.OrdinalIgnoreCase))
                throw new IOException("备份期间文档已变化。");
            return backup;
        }

        private IProgress<IReadOnlyList<IssueItem>> CreateIssueProgressReporter(long generation)
        {
            return new Progress<IReadOnlyList<IssueItem>>(batch =>
            {
                if (generation != Interlocked.Read(ref issueProgressGeneration))
                {
                    return;
                }

                if (batch == null || batch.Count == 0)
                {
                    return;
                }

                if (currentOperationCancellation == null || currentOperationCancellation.IsCancellationRequested) return;
                progressiveIssues.AddRange(batch);
                if (ReferenceEquals(itemsIssueList.ItemsSource, progressiveIssues))
                    currentIssueView?.Refresh();
                else BindIssueList(progressiveIssues);
                txtErrCount.Text = progressiveIssues.Count.ToString();
                emptyScanState.Visibility = Visibility.Collapsed;
                txtFooterStatus.Text = $"正在扫描，已接收 {progressiveIssues.Count} 条阶段性结果，完成后可定位和修复。";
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
            progressiveIssues.Clear();
            return generation;
        }

        private void BindIssueList()
        {
            BindIssueList(currentIssues);
        }

        private void BindIssueList(IEnumerable<IssueItem> source)
        {
            itemsIssueList.ItemsSource = source;
            currentIssueView = CollectionViewSource.GetDefaultView(itemsIssueList.ItemsSource);
            if (currentIssueView != null)
            {
                currentIssueView.Filter = IssueMatchesFilter;
            }
        }

        private void IssueFilter_TextChanged(object sender, TextChangedEventArgs e)
        {
            currentIssueView?.Refresh();
        }

        private bool IssueMatchesFilter(object value)
        {
            IssueItem issue = value as IssueItem;
            if (issue == null || issue.IsIgnored)
            {
                return false;
            }

            string query = txtIssueFilter == null ? string.Empty : (txtIssueFilter.Text ?? string.Empty).Trim();
            if (query.Length == 0)
            {
                return true;
            }

            return ContainsIgnoreCase(issue.OriginalText, query) ||
                   ContainsIgnoreCase(issue.RecommendFix, query) ||
                   ContainsIgnoreCase(issue.RuleTitle, query) ||
                   ContainsIgnoreCase(issue.Desc, query) ||
                   ContainsIgnoreCase(issue.Type, query);
        }

        private static bool ContainsIgnoreCase(string value, string query)
        {
            return !string.IsNullOrEmpty(value) &&
                   value.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;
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
            if (currentOperationCancellation != null) return;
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
                if (!IsResultForDocument(doc))
                {
                    ShowToast("该问题属于另一份文档，请重新扫描。");
                    return;
                }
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

        private bool EnsureIssueBookmark(Word.Document doc, IssueItem issue)
        {
            string bookmarkName = CorrectionTracker.CreateBookmarkName(issue.IssueId, issue.Type);
            if (doc.Bookmarks.Exists(bookmarkName))
            {
                return DocumentScanContext.RangeTextMatches(doc.Bookmarks[bookmarkName].Range, issue.OriginalText);
            }

            if (currentSnapshot != null && IsSnapshotForDocument(doc))
            {
                using (DocumentScanContext.Begin(doc, currentSnapshot))
                {
                    return EnsureIssueBookmarkWithinCurrentContext(doc, issue);
                }
            }

            if (hasCurrentProtectionSnapshot && IsResultForDocument(doc))
            {
                Word.Range range = DocumentScanContext.CreateRangeFromTextSpan(
                    doc,
                    issue.Start,
                    issue.End - issue.Start,
                    issue.OriginalText);
                if (range == null || ProtectedRangeService.IntersectsAnyRange(
                    currentProtectionRanges, range.Start, range.End))
                {
                    return false;
                }

                return !string.IsNullOrEmpty(CorrectionTracker.Instance.CreateBookmark(
                    doc,
                    issue.IssueId,
                    range,
                    issue.Type,
                    true));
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

        private void AdjustIssueOffsetsAfterMutation(IssueItem changedIssue, int newLength, int delta)
        {
            int originalEnd = changedIssue.End;
            changedIssue.End = changedIssue.Start + newLength;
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

        private void AdjustProtectedRangesAfterMutation(int originalTextEnd, int delta)
        {
            if (!hasCurrentProtectionSnapshot || delta == 0)
            {
                return;
            }

            int documentPivot = currentResultContentStart + originalTextEnd;
            foreach (ProtectedTextRange range in currentProtectionRanges)
            {
                if (range.Start >= documentPivot)
                {
                    range.Start += delta;
                    range.End += delta;
                }
                else if (range.End > documentPivot)
                {
                    // A validated correction should never overlap a protected
                    // range. Discard the cheap snapshot if Word reports one.
                    currentProtectionRanges.Clear();
                    hasCurrentProtectionSnapshot = false;
                    return;
                }
            }
        }

        private bool IsSnapshotForDocument(Word.Document doc)
        {
            if (doc == null || currentSnapshotDocument == null || !IsResultForDocument(doc))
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

        private bool IsResultForDocument(Word.Document doc)
        {
            string identity = GetDocumentIdentitySafe(doc);
            return !string.IsNullOrEmpty(currentResultDocumentIdentity) &&
                   AreSameDocument(currentResultDocument, currentResultDocumentIdentity, doc, identity);
        }

        private static bool AreSameDocument(
            Word.Document expectedDocument,
            string expectedIdentity,
            Word.Document candidateDocument,
            string candidateIdentity)
        {
            if (ReferenceEquals(expectedDocument, candidateDocument))
            {
                return true;
            }

            if (!string.IsNullOrEmpty(expectedIdentity) &&
                string.Equals(expectedIdentity, candidateIdentity, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            try
            {
                string expectedPath = expectedDocument?.FullName;
                string candidatePath = candidateDocument?.FullName;
                return !string.IsNullOrEmpty(expectedPath) &&
                       string.Equals(expectedPath, candidatePath, StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private static string GetDocumentIdentitySafe(Word.Document doc)
        {
            if (doc == null)
            {
                return null;
            }

            try
            {
                return DocumentStateManager.GetDocumentIdentity(doc);
            }
            catch
            {
                return null;
            }
        }

        private void BindResultDocument(Word.Document doc, DocumentSnapshot snapshot)
        {
            currentResultDocumentIdentity = GetDocumentIdentitySafe(doc);
            currentResultDocument = doc;
            currentResultContentStart = snapshot?.ContentStart ?? 0;
            currentProtectionRanges = new List<ProtectedTextRange>();
            if (snapshot?.ProtectedRanges != null)
            {
                foreach (ProtectedTextRange range in snapshot.ProtectedRanges.Ranges)
                {
                    currentProtectionRanges.Add(new ProtectedTextRange
                    {
                        Start = range.Start,
                        End = range.End,
                        Source = range.Source
                    });
                }
                hasCurrentProtectionSnapshot = true;
            }
            else
            {
                hasCurrentProtectionSnapshot = false;
            }
        }

        private void ClearCurrentDocumentView(string status, bool showOverview = true)
        {
            scanComplete = false;
            scanTruncated = false;
            currentIssues.Clear();
            ResetIssueProgress();
            currentSnapshot = null;
            currentSnapshotDocument = null;
            currentResultDocumentIdentity = null;
            currentResultDocument = null;
            currentProtectionRanges.Clear();
            hasCurrentProtectionSnapshot = false;
            itemsIssueList.ItemsSource = null;
            txtErrCount.Text = "0";
            txtFooterStatus.Text = status;
            if (showOverview) ShowPanel("overview");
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

        private async void StartKeywordSearch_Click(object sender, RoutedEventArgs e)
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

            CancellationTokenSource operation = null;
            try
            {
                operation = await BeginOperationAsync(doc);
                txtFooterStatus.Text = "正在检索关键词并分批标记…";
                await YieldToWordUiAsync(operation.Token);
                await RunKeywordSearchOptimizedAsync(
                    doc,
                    keywords,
                    caseSensitive,
                    wholeWord,
                    operation.Token);
            }
            catch (OperationCanceledException)
            {
                txtSearchStatsResult.Text = "关键词检索已取消；已经完成的标记予以保留。";
                boxSearchStats.Visibility = Visibility.Visible;
            }
            catch (Exception ex)
            {
                MessageBox.Show("关键词查找标记发生错误：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                EndOperation(operation);
            }
        }

        private async Task RunKeywordSearchOptimizedAsync(
            Word.Document doc,
            string keywords,
            bool caseSensitive,
            bool wholeWord,
            CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            txtSearchStatsResult.Text = "正在读取正文并构建保护区索引...";
            boxSearchStats.Visibility = Visibility.Visible;
            progressAudit.Value = 5;

            var snapshot = await DocumentSnapshotBuilder.BuildAsync(doc,
                SnapshotFeatures.Text | SnapshotFeatures.ProtectedRanges, null, cancellationToken);
            if (!snapshot.IsComplete) throw new InvalidOperationException(string.Join("；", snapshot.Warnings));
            int contentStart = snapshot.ContentStart;
            int contentEnd = snapshot.ContentEnd;
            string rawText = snapshot.FullText;
            var protectedRanges = new List<ProtectedTextRange>(snapshot.ProtectedRanges.Ranges);
            string searchableText = await Task.Run(
                () => ProtectedRangeService.MaskProtectedText(rawText, protectedRanges, contentStart),
                cancellationToken);

            await ShadingManager.ClearModuleShadingAsync(doc, "keyword", cancellationToken);
            progressAudit.Value = 25;
            txtSearchStatsResult.Text = "正在后台匹配关键词...";

            KeywordSearchComputation computation = await Task.Run(() =>
            {
                var result = new KeywordSearchComputation();
                string[] terms = ParseKeywordTermsFast(keywords, out bool termsWereTruncated);
                result.TermsWereTruncated = termsWereTruncated;
                MultiPatternTextMatcher matcher = MultiPatternTextMatcher.Build(
                    terms, caseSensitive);
                int candidateCount = 0;
                foreach (MultiPatternTextMatch match in matcher.FindMatches(
                    searchableText, cancellationToken, MaxKeywordCandidateMatches + 1))
                {
                    candidateCount++;
                    if (candidateCount > MaxKeywordCandidateMatches)
                    {
                        result.WasTruncated = true;
                        break;
                    }

                    if (wholeWord && !IsKeywordBoundaryMatch(searchableText, match.Start, match.Length))
                    {
                        continue;
                    }

                    result.TotalCount++;
                    if (!result.FoundByTerm.ContainsKey(match.Term))
                    {
                        result.FoundByTerm[match.Term] = 0;
                    }
                    result.FoundByTerm[match.Term]++;

                    if (result.MatchesToMark.Count < MaxKeywordWordMarkers)
                    {
                        result.MatchesToMark.Add(match);
                    }

                    if (result.TotalCount >= MaxKeywordTextMatches)
                    {
                        result.WasTruncated = true;
                        break;
                    }
                }

                return result;
            }, cancellationToken);

            progressAudit.Value = 55;
            const int markerBatchSize = 10;
            int batchEnd = 0;
            for (int batchStart = 0; batchStart < computation.MatchesToMark.Count; batchStart = batchEnd)
            {
                cancellationToken.ThrowIfCancellationRequested();
                EnsureOperationDocumentIsActive(doc, cancellationToken);
                int limit = Math.Min(batchStart + markerBatchSize, computation.MatchesToMark.Count);
                var slice = System.Diagnostics.Stopwatch.StartNew();
                RunWithWordUiPaused(() =>
                {
                    for (int i = batchStart; i < limit; i++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (i > batchStart && slice.ElapsedMilliseconds >= 32) break;
                        batchEnd = i + 1;
                        MultiPatternTextMatch match = computation.MatchesToMark[i];
                        int absoluteStart = contentStart + match.Start;
                        int absoluteEnd = absoluteStart + match.Length;
                        if (absoluteStart < contentStart || absoluteEnd > contentEnd)
                        {
                            continue;
                        }

                        Word.Range range = doc.Range(absoluteStart, absoluteEnd);
                        string expectedText = rawText.Substring(match.Start, match.Length);
                        if (!DocumentScanContext.RangeTextMatches(range, expectedText))
                        {
                            continue;
                        }

                        string issueId = Guid.NewGuid().ToString();
                        if (!string.IsNullOrEmpty(CorrectionTracker.Instance.CreateBookmark(
                            doc,
                            issueId,
                            range,
                            "keyword",
                            true)))
                        {
                            // Matching ran against text with every protected range
                            // masked out, so repeating the full protection scan for
                            // each Word marker is both redundant and very costly.
                            ShadingManager.ApplyActiveShading(range, "keyword", true);
                            computation.MarkedCount++;
                        }
                    }
                });

                progressAudit.Value = 55 + batchEnd * 45 / Math.Max(1, computation.MatchesToMark.Count);
                txtSearchStatsResult.Text = $"正在分批创建标记... ({batchEnd}/{computation.MatchesToMark.Count})";
                await YieldToWordUiAsync(cancellationToken);
            }

            progressAudit.Value = 100;
            boxSearchStats.Visibility = Visibility.Visible;
            txtSearchStatsResult.Text = BuildKeywordStatsText(
                computation.TotalCount,
                computation.MarkedCount,
                computation.FoundByTerm) +
                (computation.WasTruncated ? " 已达到命中统计上限，后续匹配未继续展开。" : string.Empty) +
                (computation.TermsWereTruncated ? " 关键词数量或长度超过安全预算，超出部分未执行。" : string.Empty);
            ShowToast($"关键词检索完成：找到 {computation.TotalCount} 处，已标记 {computation.MarkedCount} 处。");
        }

        private sealed class KeywordSearchComputation
        {
            public int TotalCount { get; set; }
            public int MarkedCount { get; set; }
            public bool WasTruncated { get; set; }
            public bool TermsWereTruncated { get; set; }
            public List<MultiPatternTextMatch> MatchesToMark { get; } = new List<MultiPatternTextMatch>();
            public Dictionary<string, int> FoundByTerm { get; } = new Dictionary<string, int>(StringComparer.Ordinal);
        }

        private static string[] ParseKeywordTermsFast(string keywords, out bool wasTruncated)
        {
            wasTruncated = false;
            string input = keywords ?? string.Empty;
            var terms = new List<string>(Math.Min(64, MaxKeywordTerms));
            int termStart = 0;
            for (int i = 0; i <= input.Length; i++)
            {
                bool atEnd = i == input.Length;
                if (!atEnd && !IsKeywordSeparator(input[i]))
                {
                    continue;
                }

                int length = i - termStart;
                if (length > 0)
                {
                    string term = input.Substring(termStart, length).Trim();
                    if (term.Length > MaxKeywordTermLength)
                    {
                        wasTruncated = true;
                    }
                    else if (term.Length > 0)
                    {
                        if (terms.Count >= MaxKeywordTerms)
                        {
                            wasTruncated = true;
                            break;
                        }
                        terms.Add(term);
                    }
                }

                termStart = i + 1;
            }

            return terms.ToArray();
        }

        private static bool IsKeywordSeparator(char value)
        {
            return value == ',' || value == '\uFF0C' || value == ';' ||
                   value == '\uFF1B' || value == '\r' || value == '\n';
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
                return $"共查找到 {totalCount} 处匹配的关键词。";
            }

            var parts = new List<string>();
            foreach (var item in foundByTerm)
            {
                parts.Add(item.Key + " " + item.Value + "处");
            }

            return $"共查找到 {totalCount} 处匹配的关键词：" + string.Join("；", parts);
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

            if (!SettingsManager.TrySave(out string saveError))
            {
                OnSettingsChanged();
                MessageBox.Show("设置保存失败：" + saveError, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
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
            if (!SettingsManager.TrySave(out string saveError))
            {
                OnSettingsChanged();
                MessageBox.Show("角标设置保存失败：" + saveError, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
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

                        if (!SettingsManager.TrySave(out string saveError))
                        {
                            OnSettingsChanged();
                            throw new IOException("导入后的配置无法保存：" + saveError);
                        }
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

        private bool TryStartUndoRecord(string name)
        {
            try
            {
                Globals.ThisAddIn.Application.UndoRecord.StartCustomRecord(name);
                return true;
            }
            catch
            {
                return false;
            }
        }

        private void EndUndoRecord()
        {
            try
            {
                Globals.ThisAddIn.Application.UndoRecord.EndCustomRecord();
            }
            catch
            {
            }
        }

        private async Task<CancellationTokenSource> BeginOperationAsync(Word.Document doc)
        {
            string requestedDocumentIdentity = GetDocumentIdentitySafe(doc);
            if (string.IsNullOrEmpty(requestedDocumentIdentity))
            {
                throw new OperationCanceledException("The target Word document is no longer available.");
            }

            long request = Interlocked.Increment(ref latestOperationRequest);
            CancellationTokenSource previous = currentOperationCancellation;
            if (previous != null)
            {
                previous.Cancel();
            }

            await operationGate.WaitAsync();
            if (request != Interlocked.Read(ref latestOperationRequest))
            {
                operationGate.Release();
                throw new OperationCanceledException("A newer Word operation superseded this request.");
            }

            try
            {
                EnsureOperationDocumentIsActive(doc, CancellationToken.None);
            }
            catch
            {
                operationGate.Release();
                throw;
            }

            var next = new CancellationTokenSource();
            currentOperationCancellation = next;
            currentOperationDocumentIdentity = requestedDocumentIdentity;
            currentOperationDocument = doc;
            operationFooter.Visibility = Visibility.Visible;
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
                currentOperationDocumentIdentity = null;
                currentOperationDocument = null;
                btnCancelOperation.Visibility = Visibility.Collapsed;
                operationFooter.Visibility = panelActiveScan.Visibility;
                progressAudit.IsIndeterminate = false;
            }

            operation.Dispose();
            operationGate.Release();
        }

        private void EnsureOperationDocumentIsActive(Word.Document doc, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string requestedIdentity = GetDocumentIdentitySafe(doc);
            Word.Document activeDocument = null;
            try
            {
                activeDocument = Globals.ThisAddIn.Application.ActiveDocument;
            }
            catch
            {
            }

            string activeIdentity = GetDocumentIdentitySafe(activeDocument);
            if (string.IsNullOrEmpty(requestedIdentity) ||
                !AreSameDocument(doc, requestedIdentity, activeDocument, activeIdentity))
            {
                throw new OperationCanceledException("The active Word document changed during the operation.");
            }
        }

        private static async Task YieldToWordUiAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await System.Windows.Threading.Dispatcher.Yield(
                System.Windows.Threading.DispatcherPriority.Background);
            cancellationToken.ThrowIfCancellationRequested();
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

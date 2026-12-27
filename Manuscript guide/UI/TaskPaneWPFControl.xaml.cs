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
        private long issueProgressGeneration;
        private RadioButton radUseNativeSubscript;
        private RadioButton radUseUnicodeSubscript;
        private readonly List<CheckBox> ruleCheckBoxes = new List<CheckBox>();
        private bool isLoadingSettings;
        private bool scanComplete;
        private bool scanTruncated;
        private DocumentSnapshot currentSnapshot;
        private Word.Document currentSnapshotDocument;
        private string currentResultDocumentIdentity;
        private Word.Document currentResultDocument;
        private List<ProtectedTextRange> currentProtectionRanges = new List<ProtectedTextRange>();
        private int currentResultContentStart;
        private bool hasCurrentProtectionSnapshot;
        private BodyCheckpoint lastSingleEdit;

        // Hidden field instructions can shift Word coordinates without changing
        // visible body text. Recheck both before using a retained position.
        private sealed class BodyCheckpoint
        {
            private readonly int end;
            internal int End => end;
            private readonly string text;

            internal BodyCheckpoint(Word.Document document)
            {
                var body = document.Content;
                end = body.End;
                text = body.Text;
            }

            internal bool Matches(Word.Document document)
            {
                var body = document.Content;
                return body.End == end && string.Equals(body.Text, text, StringComparison.Ordinal);
            }
        }
        private bool updatingFilter;
        private ReviewPlan displayedReview;
        private ReviewPlan.Index reviewIndex;
        private string lastBackupIdentity;
        private string lastBackupFile;

        private readonly Word.Application host;
        private readonly Action<string> notify;
        private Word.Application WordHost => host ?? Globals.ThisAddIn.Application;

        internal static string RunningVersion
        {
            get
            {
                Version version = typeof(TaskPaneWPFControl).Assembly.GetName().Version;
                if (version == null) return "版本未知";
                return version.ToString(version.Revision > 0 ? 4 : version.Build >= 0 ? 3 : 2);
            }
        }

        private static string DescribeRuntimeSource(string path)
        {
            if (string.IsNullOrEmpty(path)) return "来源未知";
            foreach (var folder in new[] { Environment.SpecialFolder.LocalApplicationData, Environment.SpecialFolder.ApplicationData })
            {
                string root = Environment.GetFolderPath(folder);
                if (string.IsNullOrEmpty(root)) continue;
                string directory = Path.Combine(root, "ManuscriptGuide") + Path.DirectorySeparatorChar;
                if (path.StartsWith(directory, StringComparison.OrdinalIgnoreCase))
                    return folder == Environment.SpecialFolder.LocalApplicationData ? "本机安装" : "旧版安装目录";
            }
            string normalized = path.Replace('\\', '/');
            if (normalized.IndexOf("/bin/Debug/", StringComparison.OrdinalIgnoreCase) >= 0 ||
                normalized.IndexOf("/bin/Release/", StringComparison.OrdinalIgnoreCase) >= 0 ||
                normalized.IndexOf("/obj/Debug/", StringComparison.OrdinalIgnoreCase) >= 0 ||
                normalized.IndexOf("/obj/Release/", StringComparison.OrdinalIgnoreCase) >= 0)
                return "开发目录";
            return "其他目录";
        }

        private void ShowRuntimeInfo()
        {
            // VSTO may shadow-copy the assembly. Location identifies the loaded
            // binary, while a local CodeBase can identify its original directory.
            var assembly = typeof(TaskPaneWPFControl).Assembly;
            string location = null, original = null;
            string source = "来源未知";
            try
            {
                location = assembly.Location;
                if (Uri.TryCreate(assembly.CodeBase, UriKind.Absolute, out Uri uri) && uri.IsFile)
                    original = uri.LocalPath;
                source = DescribeRuntimeSource(original ?? location);
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is NotSupportedException ||
                                       ex is IOException || ex is ArgumentException || ex is UriFormatException)
            {
                // Missing loader metadata must never prevent the pane from opening.
            }

            runtimeSummary.Text = $"ManuCheck {RunningVersion} · {source}";
            txtRuntimeDetails.Text = runtimeSummary.Text + Environment.NewLine + "加载路径  " +
                (string.IsNullOrEmpty(location) ? "无法读取" : location);
            if (!string.IsNullOrEmpty(original) && !string.Equals(location, original, StringComparison.OrdinalIgnoreCase))
                txtRuntimeDetails.Text += Environment.NewLine + "原始路径  " + original;
        }

        private void CopyRuntimeInfo_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Clipboard.SetText(txtRuntimeDetails.Text);
                ShowToast("已复制插件版本和加载路径。");
            }
            catch (Exception ex) when (ex is System.Runtime.InteropServices.ExternalException || ex is System.Security.SecurityException)
            {
                ShowToast("暂时无法复制，请稍后重试。");
            }
        }

        private void ShowNotice(string text, string title, MessageBoxButton buttons, MessageBoxImage icon)
        {
            if (operations.IsClosed) return;
            if (notify != null) notify(text);
            else MessageBox.Show(text, title, buttons, icon);
        }

        private Word.Document GetActiveDocument()
        {
            try { return WordHost.ActiveDocument; }
            catch (System.Runtime.InteropServices.COMException) { return null; }
        }

        public TaskPaneWPFControl() : this(null, null) { }

        internal TaskPaneWPFControl(Word.Application application, Action<string> notification)
        {
            host = application;
            notify = notification;
            InitializeComponent();
            ApplyPanePalette(SystemParameters.HighContrast);
            ShowRuntimeInfo();
            BuildHomePanel();
            InitializeFormatting();
            ShowPanel("overview");

            // Register global event handlers from Ribbon or settings changes
            SystemParameters.StaticPropertyChanged += OnSystemAppearanceChanged;
            EventBus.ReviewRequested += OnReviewRequested;
            EventBus.ScanTriggered += OnScanTriggered;
            EventBus.FullScanRequested += OnFullScanRequested;
            EventBus.FullFixRequested += OnFullFixRequested;
            EventBus.ClearHighlightsRequested += OnClearHighlightsRequested;
            EventBus.OpenSettingsRequested += OnOpenSettingsRequested;
            EventBus.SettingsChanged += OnSettingsChanged;

            // Build the large rule editor only when the settings tab opens.
            var settings = SettingsManager.Current;
            scanSettingsHash = DocumentStateManager.ComputeSettingsHash(settings);
            LoadReviewOptions(settings);
            RefreshJournalBadge();
            RefreshSettingsWarning();
            UpdateReviewControls();
        }

        private long resultVersion;

        public void HandleActiveDocumentChanged(Word.Document doc) => ObserveDocument(doc, false);

        public void HandleDocumentClosing(Word.Document doc)
        {
            if (operations.IsClosed) return;
            ObserveDocument(doc, true);
            HostCleanup.Run(() => DocumentStateManager.InvalidateDocument(doc),
                () => CorrectionTracker.Instance.Clear(doc), ProtectedRangeService.InvalidateCache);
        }

        private void ObserveDocument(Word.Document doc, bool closing)
        {
            if (operations.IsClosed) return;
            var identity = GetDocumentIdentitySafe(doc);
            // Revoke permission during the Word event. Defer only presentation.
            // A queued event cannot clear a newer result or cancel a later job.
            long version = resultVersion;
            bool Retired(string target) => target != null && (string.IsNullOrEmpty(identity) ||
                string.Equals(target, identity, StringComparison.OrdinalIgnoreCase) == closing);
            bool retire = Retired(currentResultDocumentIdentity) ||
                (ActiveOperation?.Kind == OperationKind.Scan && Retired(ActiveOperation.DocumentId));
            operations.DocumentChanged(identity, closing);
            if (Retired(submissionIdentity) || Retired(deferredDocument)) ClearSubmission("文档已切换或关闭，请重新核验。");
            InvalidateFormattingPreview();
            if (!retire || Dispatcher.HasShutdownStarted) return;
            scanComplete = false;
            hasCurrentProtectionSnapshot = false;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                if (operations.IsClosed || version != resultVersion) return;
                ClearCurrentDocumentView(closing ? "文档已关闭，已清除关联结果。" : "已切换文档，请重新检查。");
            }));
        }

        public void Shutdown()
        {
            if (operations.IsClosed) return;
            operations.Shutdown();
            HostCleanup.Run(
                StopAppearanceWatch,
                () => SystemParameters.StaticPropertyChanged -= OnSystemAppearanceChanged,
                () => EventBus.ReviewRequested -= OnReviewRequested,
                () => EventBus.ScanTriggered -= OnScanTriggered,
                () => EventBus.FullScanRequested -= OnFullScanRequested,
                () => EventBus.FullFixRequested -= OnFullFixRequested,
                () => EventBus.ClearHighlightsRequested -= OnClearHighlightsRequested,
                () => EventBus.OpenSettingsRequested -= OnOpenSettingsRequested,
                () => EventBus.SettingsChanged -= OnSettingsChanged,
                () => EventBus.PublishReviewState(new ReviewState()),
                () => { if (toastTimer != null) { toastTimer.Stop(); toastTimer.Tick -= HideToast; toastTimer = null; } },
                InvalidateFormattingPreview,
                ResetReviewSession);
        }

        private void OnScanTriggered(string moduleType)
        {
            this.Dispatcher.Invoke(() =>
            {
                this.Visibility = Visibility.Visible;
                if (!operations.CanStartScan || (moduleType == "keyword" && !IsIdle)) return;
                if (moduleType == "keyword")
                {
                    ShowPanel("keyword");
                }
                else
                {
                    ShowPanel("active");
                    txtTitleText.Text = DiagnosticModuleRegistry.GetDisplayName(moduleType);

                    // Execute actual scan
                    RunActiveScan(moduleType);
                }
            });
        }

        private void OnFullScanRequested()
        {
            this.Dispatcher.Invoke(async () =>
            {
                if (!operations.CanStartScan) return;
                this.Visibility = Visibility.Visible;
                ShowPanel("active");
                txtTitleText.Text = "全文校对";
                await RunFullScanAsync();
            });
        }

        private void OnFullFixRequested()
        {
            this.Dispatcher.Invoke(async () =>
            {
                if (!operations.CanStartScan) return;
                this.Visibility = Visibility.Visible;
                ShowPanel("active");
                if (selectionSession != null)
                {
                    ShowToast("当前仅校对选区。如需全文修复，请先返回全文。");
                    return;
                }
                txtTitleText.Text = "全文修复";

                if (!await RunFullScanAsync()) return;
                var review = displayedReview;
                if (review == null || review.Changes.Count == 0)
                {
                    ShowToast("全文没有符合批量修复条件的建议。");
                    return;
                }
                string backup = SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix")
                    ? "修改前会先备份，本地有未保存内容时会先保存。" : "注意，自动备份已关闭。";
                string prompt = $"本次将修改全文 {review.Changes.Count} 处，保留 {review.ManualCount} 处供人工确认。\n{backup}\n\n确认执行全文修复吗？";
                if (notify != null) { notify(prompt); return; }
                if (MessageBox.Show(prompt, "全文修复", MessageBoxButton.YesNo, MessageBoxImage.Question,
                        MessageBoxResult.No) == MessageBoxResult.Yes && ReferenceEquals(review, displayedReview))
                    await FixCurrentIssuesAsync(true);
            });
        }

        private void ShowPanel(string panelName)
        {
            if (operations.IsClosed) return;
            if (panelName == "rules" || panelName == "overview") RefreshSettingsWarning();
            operationFooter.Visibility = panelName == "active" || !IsIdle
                ? Visibility.Visible : Visibility.Collapsed;
            if (panelName != "format") InvalidateFormattingPreview();
            foreach (var button in new[] { btnHome, btnResults, btnFormatting, btnSettings })
                SetIsCurrentPage(button, (string)button.Tag == (panelName == "language" || panelName == "science" || panelName == "repairs" || panelName == "keyword" || panelName == "journal" || panelName == "submission" ? "overview" : panelName));
            panelLanguage.Visibility = panelScience.Visibility = panelRepairs.Visibility = Visibility.Collapsed;
            panelFormat.Visibility = Visibility.Collapsed;
            panelJournal.Visibility = Visibility.Collapsed;
            panelSubmission.Visibility = Visibility.Collapsed;
            panelOverview.Visibility = Visibility.Collapsed;
            panelActiveScan.Visibility = Visibility.Collapsed;
            panelKeyword.Visibility = Visibility.Collapsed;
            panelRules.Visibility = Visibility.Collapsed;

            switch (panelName)
            {
                case "language": panelLanguage.Visibility = Visibility.Visible; break;
                case "science": panelScience.Visibility = Visibility.Visible; break;
                case "repairs":
                    panelRepairs.Visibility = Visibility.Visible;
                    RefreshRepairPage();
                    break;
                case "submission":
                    panelSubmission.Visibility = Visibility.Visible;
                    break;
                case "journal":
                    if (!ReferenceEquals(journalPicker.ItemsSource, SettingsManager.Current.JournalStandards))
                        RefreshJournalPage();
                    panelJournal.Visibility = Visibility.Visible;
                    break;
                case "format":
                    panelFormat.Visibility = Visibility.Visible;
                    break;
                case "overview":
                    panelOverview.Visibility = Visibility.Visible;
                    txtTitleText.Text = "论文校对";
                    break;
                case "active":
                    panelActiveScan.Visibility = Visibility.Visible;
                    break;
                case "keyword":
                    RefreshKeywordColor();
                    panelKeyword.Visibility = Visibility.Visible;
                    txtTitleText.Text = "关键词标记";
                    break;
                case "rules":
                    LoadSettingsToUI();
                    panelRules.Visibility = Visibility.Visible;
                    txtTitleText.Text = "高级设置";
                    break;
            }
        }

        private void ClosePane_Click(object sender, RoutedEventArgs e)
        {
            operations.Cancel(false);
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
            if (panelRules.Visibility == Visibility.Visible || !IsIdle) return;
            ShowPanel("rules");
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
            // A same-path file reopened in another Word instance is a different
            // target. A Save As changes the identity even when the RCW survives.
            return expectedDocument != null && candidateDocument != null &&
                !string.IsNullOrEmpty(expectedIdentity) &&
                string.Equals(expectedIdentity, candidateIdentity, StringComparison.OrdinalIgnoreCase);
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
            ++resultVersion;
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

        private void ResetReviewSession()
        {
            ++resultVersion;
            scanComplete = false;
            scanTruncated = false;
            if (selectionSession != null) currentModuleType = "";
            selectionSession = null;
            currentIssues.Clear();
            reviewIndex = null;
            ignoredSuggestions.Clear();
            ResetIssueProgress();
            displayedReview = null;
            lastSingleEdit = null;
            itemsIssueList.ItemsSource = null;
            currentSnapshot = null;
            currentSnapshotDocument = null;
            btnOpenBackup.Visibility = Visibility.Collapsed;
            btnOpenBackup.Tag = null;
            currentResultDocumentIdentity = null;
            currentResultDocument = null;
            currentProtectionRanges.Clear();
            hasCurrentProtectionSnapshot = false;
        }

        private void ClearCurrentDocumentView(string status, bool showOverview = true)
        {
            ResetReviewSession();
            if (operations.IsClosed) return;
            txtReviewSummary.Text = "请重新扫描。";
            UpdateReviewControls();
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


    }
}

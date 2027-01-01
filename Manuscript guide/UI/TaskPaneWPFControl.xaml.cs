using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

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
            string root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (!string.IsNullOrEmpty(root) && path.StartsWith(Path.Combine(root, "ManuscriptGuide") +
                Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return "本机安装";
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
            if (!IsCurrentWindow) return null;
            try { return WordHost.ActiveDocument; }
            catch (System.Runtime.InteropServices.COMException) { return null; }
        }

        private readonly Func<bool> restorePaneWidths;

        private void RestorePaneWidths_Click(object sender, RoutedEventArgs e)
        {
            if (restorePaneWidths == null || !IsCurrentWindow) return;
            ShowToast(restorePaneWidths()
                ? "已恢复所有模块的默认侧栏宽度。"
                : "当前窗口已恢复，部分宽度设置未能清除。");
        }

        public TaskPaneWPFControl() : this(null, null) { }

        internal TaskPaneWPFControl(Word.Application application, Action<string> notification)
            : this(application, notification, null, null) { }

        internal TaskPaneWPFControl(Word.Application application, Action<string> notification,
            Action<string, string, FrameworkElement> open, Func<bool> current, Func<bool> restoreWidths = null)
        {
            host = application;
            currentWindow = current;
            notify = notification;
            restorePaneWidths = restoreWidths;
            InitializeComponent();
            btnRestoreWidths.IsEnabled = restorePaneWidths != null;
            if (open == null)
            {
                void PositionNotice() => borderToast.Margin = new Thickness(0, 0, 0,
                    panelRepairs.Visibility == Visibility.Visible ? Math.Max(56, repairActionHost.ActualHeight + 8) : 56);
                repairActionHost.SizeChanged += (s, e) => PositionNotice();
                panelRepairs.IsVisibleChanged += (s, e) => PositionNotice();
            }
            ApplyPanePalette(SystemParameters.HighContrast);
            ShowRuntimeInfo();
            BuildHomePanel();
            // Standalone hosts expose every page immediately. A Word module
            // host can defer the font catalogue until formatting is requested.
            InitializeFormatting(loadFonts: open == null);
            ShowPanel("overview");

            openModule = open;
            SystemParameters.StaticPropertyChanged += OnSystemAppearanceChanged;
            // Standalone hosts receive commands directly. Word dispatches once to its active window.
            if (open == null)
            {
                EventBus.ReviewRequested += OnReviewRequested;
                EventBus.ScanTriggered += OnScanTriggered;
                EventBus.FullScanRequested += OnFullScanRequested;
                EventBus.FullFixRequested += OnFullFixRequested;
                EventBus.ClearHighlightsRequested += OnClearHighlightsRequested;
                EventBus.OpenSettingsRequested += OnOpenSettingsRequested;
            }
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

        private void GotoSettings_Click(object sender, RoutedEventArgs e) => OnOpenSettingsRequested();

        private void ClearCurrentDocumentView(string status, bool showOverview = true)
        {
            ResetReviewSession();
            if (operations.IsClosed) return;
            txtReviewSummary.Text = "请重新扫描。";
            UpdateReviewControls();
            txtFooterStatus.Text = status;
            if (showOverview) ShowPanel("overview");
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private SubmissionReport submissionReport;

        private string submissionIdentity;

        private string submissionPolicyKey;

        private SubmissionReport deferredReport;

        private string deferredDocument;

        private bool settingSubmissionFilters;

        private SubmissionReport.Comparison submissionComparison;

        private const string ChangesGroup = "最近一次变化";

        private static string PolicyIdentity(JournalStandard journal) => journal == null ? "" :
            journal.Id + "\n" + journal.Name + "\n" + (journal.ScriptEnabled ? journal.RuleScript : "");

        private void CheckSubmissionPolicy(PluginSettings settings)
        {
            if (submissionPolicyKey == null || submissionPolicyKey == PolicyIdentity(JournalStandards.Active(settings))) return;
            bool checking = ActiveOperation?.Kind == OperationKind.Submission;
            if (checking) operations.Cancel(true);
            var report = submissionReport;
            var document = submissionIdentity;
            ClearSubmission("期刊要求已变化，请重新核验。");
            // Single-use analysis input only. Stale rows must not remain on screen or be exportable.
            if (!checking && report != null && !string.IsNullOrEmpty(document))
            {
                deferredReport = report;
                deferredDocument = document;
            }
        }

        private void ClearSubmission(string message)
        {
            deferredReport = null;
            deferredDocument = null;
            submissionReport = null;
            submissionIdentity = null;
            submissionPolicyKey = null;
            submissionComparison = null;
            ResetSubmissionQueue(true);
            btnSubmissionQueue.IsEnabled = false;
            btnSubmissionChanges.Visibility = Visibility.Collapsed;
            submissionStatus.Visibility = Visibility.Visible;
            submissionGroup.ItemsSource = null;
            submissionPending.Visibility = Visibility.Visible;
            submissionGroup.IsEnabled = false;
            submissionCoverage.Visibility = Visibility.Collapsed;
            submissionCoverage.IsExpanded = false;
            submissionCoverageText.Text = "";
            submissionProfile.Text = "";
            submissionProfile.ToolTip = null;
            submissionRows.Children.Clear();
            submissionSummary.Text = message;
            submissionSummary.Visibility = Visibility.Visible;
            submissionLevels.Visibility = Visibility.Collapsed;
            homeSubmissionStatus.Text = "声明与引文";
            homeSubmissionStatus.ToolTip = null;
            submissionStatus.Text = "";
            submissionScope.Text = SubmissionReport.Scope;
            btnSubmissionExport.IsEnabled = submissionPending.IsEnabled = false;
        }

        private void OpenSubmission_Click(object sender, RoutedEventArgs e) => RunUiAsync(RunSubmissionAsync);

        private void BlindReview_Click(object sender, RoutedEventArgs e)
        {
            if (IsIdle) RunUiAsync(RunSubmissionAsync);
        }

        internal Task<bool> RunSubmissionAsync() => RefreshSubmissionAsync(null);

        private async Task<bool> RefreshSubmissionAsync(string exportPath)
        {
            if (!IsIdle) return false;
            var prior = submissionReport;
            var reuseCandidate = exportPath == null && prior == null ? deferredReport : null;
            var reuseDocument = deferredDocument;
            deferredReport = null;
            deferredDocument = null;
            string priorId = submissionIdentity;
            if (panelSubmission.Visibility != Visibility.Visible) ShowPanel("submission");
            var savedFooter = CaptureReviewFooter();
            OperationCoordinator.Lease operation = null;
            try
            {
                var doc = host == null && Globals.ThisAddIn == null ? null : GetActiveDocument();
                if (doc == null) { ClearSubmission("请先在 Word 中打开稿件。"); return false; }
                operation = await BeginOperationAsync(doc, OperationKind.Submission);
                var token = operation.Token;
                if (string.IsNullOrEmpty(priorId) || priorId != operation.DocumentId || prior != submissionReport)
                {
                    prior = null;
                    ClearSubmission("正在读取文档…");
                    if (exportPath != null) return false;
                }
                else
                {
                    // Keep measured rows in place until a new snapshot is ready.
                    submissionRows.IsEnabled = submissionGroup.IsEnabled = submissionPending.IsEnabled = false;
                    btnSubmissionChanges.IsEnabled = btnSubmissionExport.IsEnabled = false;
                    txtFooterStatus.Text = "正在读取文档…";
                }
                submissionLevels.IsEnabled = submissionTools.IsEnabled = btnSubmissionQueue.IsEnabled = false;
                var journal = JournalStandards.Active(SettingsManager.Current)?.Copy();
                submissionPolicyKey = PolicyIdentity(journal);
                bool blind = submissionBlind.IsChecked == true;
                submissionBlind.IsEnabled = false;
                btnPackageAudit.IsEnabled = btnSubmissionRun.IsEnabled = btnSubmissionReview.IsEnabled = btnSubmissionFigures.IsEnabled = false;
                progressAudit.IsIndeterminate = true;
                txtFooterStatus.Text = "正在核验投稿文件…";
                await YieldToWordUiAsync(token);
                EnsureOperationDocumentIsActive(doc, token);
                // Finish the interruptible COM work before taking the text snapshot.
                // This also keeps comments, save state and revision counts on the same pass.
                var objects = new List<SubmissionCheck>(4);
                var inline = new SubmissionHost.ObjectBatch(SubmissionHost.InlineTitle);
                var floating = new SubmissionHost.ObjectBatch(SubmissionHost.FloatingTitle);
                while (!inline.StepCollection(objects, () => doc.InlineShapes, items => items.Count,
                    (items, i) => SubmissionHost.Classify(items[i].Type), token))
                {
                    await YieldToWordUiAsync(token);
                    EnsureOperationDocumentIsActive(doc, token);
                }
                while (!floating.StepCollection(objects, () => doc.Shapes, items => items.Count,
                    (items, i) => SubmissionHost.Classify(items[i].Type), token))
                {
                    await YieldToWordUiAsync(token);
                    EnsureOperationDocumentIsActive(doc, token);
                    if (!inline.MatchesCount(() => doc.InlineShapes.Count))
                        throw new OperationCanceledException();
                }
                token.ThrowIfCancellationRequested();
                var captured = DateTime.Now;
                var export = exportPath == null ? null : new SubmissionHost.ExportState();
                var file = SubmissionHost.Capture(doc, out string text, blind, out var metadata,
                    deferObjects: true, export: export);
                file.AddRange(objects);
                if (metadata != null)
                {
                    var identity = await metadata.Result;
                    EnsureOperationDocumentIsActive(doc, token);
                    if (!doc.Saved || !string.Equals(doc.FullName, metadata.Path, StringComparison.OrdinalIgnoreCase))
                        throw new OperationCanceledException();
                    file.Add(identity);
                }
                if (prior == null) submissionSummary.Text = "正在核对摘要、声明和参考文献…";
                var reference = prior ?? (reuseDocument == operation.DocumentId ? reuseCandidate : null);
                var report = await Task.Run(() => SubmissionReport.Refresh(captured, file, text, token, journal, blind, reference), token);
                EnsureOperationDocumentIsActive(doc, token);
                if (submissionPolicyKey != PolicyIdentity(JournalStandards.Active(SettingsManager.Current)) ||
                    (metadata != null && !doc.Saved))
                    throw new OperationCanceledException();
                bool same = DisplaySubmission(report, operation.DocumentId) && prior != null;
                if (exportPath != null)
                {
                    if (!same || text == null)
                    {
                        ShowToast(text == null ? "未能读取正文，已停止导出。" : "稿件或核验项目已变化。请复核最新结果后再导出。");
                        return false;
                    }
                    var payload = new UTF8Encoding(false).GetBytes(report.ToHtml());
                    // A same-length edit can arrive while this STA awaits the background checks.
                    // Read once more after the last await, without persisting a second body.
                    if (!string.Equals(text, SubmissionHost.ReadVisibleText(doc), StringComparison.Ordinal) ||
                        !export.IsCurrent(doc) || !inline.MatchesCount(() => doc.InlineShapes.Count) ||
                        !floating.MatchesCount(() => doc.Shapes.Count) ||
                        (metadata != null && !string.Equals(doc.FullName, metadata.Path, StringComparison.OrdinalIgnoreCase)))
                    {
                        ClearSubmission("复核期间文档已变化，未导出。请重新核验。");
                        return false;
                    }
                    EnsureOperationDocumentIsActive(doc, token);
                    if (submissionReport != report || submissionPolicyKey != PolicyIdentity(JournalStandards.Active(SettingsManager.Current)))
                        throw new OperationCanceledException();
                    SettingsStore.WriteExport(exportPath, payload);
                }
                return true;
            }
            catch (OperationCanceledException)
            {
                if (!operations.IsClosed) ClearSubmission("核验已取消或文档已切换，请重新核验。");
            }
            catch (Exception ex)
            {
                if (!operations.IsClosed)
                {
                    ClearSubmission("本次核验未完成，请重试。");
                    ShowToast(ex.Message);
                }
            }
            finally
            {
                bool same = operation?.CanReport == true;
                EndOperation(operation);
                if (same) savedFooter();
                if (!operations.IsClosed)
                {
                    submissionLevels.IsEnabled = submissionTools.IsEnabled = true;
                    btnSubmissionQueue.IsEnabled = submissionReport != null;
                    submissionBlind.IsEnabled = submissionRows.IsEnabled = btnSubmissionChanges.IsEnabled = true;
                    btnPackageAudit.IsEnabled = btnSubmissionRun.IsEnabled = btnSubmissionReview.IsEnabled = btnSubmissionFigures.IsEnabled = true;
                    if (panelActiveScan.Visibility == Visibility.Visible) UpdateReviewControls();
                }
            }
            return false;
        }

        internal bool DisplaySubmission(SubmissionReport report, string identity)
        {
            var previous = !string.IsNullOrEmpty(identity) && identity == submissionIdentity ? submissionReport : null;
            bool unchanged = report.SameSnapshot(previous);
            if (!unchanged)
            {
                submissionComparison = report.Compare(previous);
                ResetSubmissionQueue(!report.SameProfile(previous));
            }
            btnSubmissionQueue.IsEnabled = true;
            submissionReport = report;
            submissionIdentity = identity;
            homeSubmissionStatus.Text = $"待办 {report.Pending} 项";
            homeSubmissionStatus.ToolTip = report.Captured.ToString("HH:mm:ss") + " · 上次全稿快照，修改后请重新核验。";
            if (unchanged)
            {
                btnSubmissionExport.IsEnabled = submissionGroup.IsEnabled = true;
                submissionPending.IsEnabled = !ShowingChanges && !CheckingQueue;
                RefreshComparisonStatus();
                return true;
            }
            submissionCoverage.Visibility = Visibility.Visible;
            submissionCoverage.Header = report.CoverageLabel;
            submissionCoverageText.Text = report.CoverageDetail;
            submissionProfile.Text = report.JournalLabel;
            submissionProfile.ToolTip = string.IsNullOrEmpty(report.Requirements) ? report.JournalLabel :
                report.JournalLabel + "\n" + report.Requirements;
            submissionSummary.Text = report.Summary;
            int selected = 0;
            if (report.SameProfile(previous))
            {
                int index = submissionGroup.SelectedIndex - 1;
                if (index >= 0 && index < previous.Groups.Count)
                {
                    var prior = previous.Groups[index].Provider;
                    for (int i = 0; i < report.Groups.Count; i++)
                        if (prior.Matches(report.Groups[i].Provider)) { selected = i + 1; break; }
                }
                else if (index == previous.Groups.Count && submissionComparison?.Count > 0)
                    selected = report.Groups.Count + 1;
            }
            else submissionCoverage.IsExpanded = false;
            settingSubmissionFilters = true;
            try
            {
                var names = new[] { "全部项目" }.Concat(report.Groups.Select(g => g.Name)).ToList();
                if (submissionComparison?.Count > 0) names.Add(ChangesGroup);
                submissionGroup.ItemsSource = names;
                submissionGroup.SelectedIndex = selected;
                submissionGroup.IsEnabled = true;
                submissionBlind.IsChecked = report.Blind;
            }
            finally { settingSubmissionFilters = false; }
            RefreshComparisonStatus();
            submissionScope.Text = SubmissionReport.Scope + " 修改后请重新核验。";
            btnSubmissionExport.IsEnabled = submissionPending.IsEnabled = true;
            RenderSubmission();
            return false;
        }

        private bool ShowingChanges => submissionComparison?.Count > 0 && submissionReport != null &&
            submissionGroup.SelectedIndex == submissionReport.Groups.Count + 1;

        private Border AddSubmissionRow(SubmissionCheck row, CheckBox mark = null)
        {
            var box = new StackPanel { Margin = new Thickness(4, 13, 4, 13) };
            var header = new DockPanel { ToolTip = "检查编号 " + row.CheckId };
            System.Windows.Automation.AutomationProperties.SetHelpText(header, "检查编号 " + row.CheckId);
            if (mark != null)
            {
                DockPanel.SetDock(mark, Dock.Left);
                header.Children.Add(mark);
            }
            if (row.Target != null)
            {
                var locate = new Button { Content = "定位", Tag = row.Target, Padding = new Thickness(4, 2, 4, 2),
                    Margin = new Thickness(5, 0, 0, 0), ToolTip = "在正文中核对并选中唯一匹配的文字" };
                locate.SetResourceReference(StyleProperty, "GhostButton");
                locate.SetResourceReference(ForegroundProperty, "PaneAccent");
                System.Windows.Automation.AutomationProperties.SetName(locate, "定位 · " + row.Title);
                locate.Click += LocateSubmission_Click;
                DockPanel.SetDock(locate, Dock.Right);
                header.Children.Add(locate);
            }
            var status = new TextBlock { Text = row.Label, FontSize = 12, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(5, 0, 0, 0) };
            status.SetResourceReference(ForegroundProperty, row.Level == SubmissionLevel.Attention ? "PanePriority" :
                row.Level == SubmissionLevel.Review ? "PaneWarning" : "PaneSecondary");
            DockPanel.SetDock(status, Dock.Right);
            header.Children.Add(status);
            header.Children.Add(new TextBlock { Text = row.Title, FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap });
            box.Children.Add(header);
            var detail = new TextBlock { Text = row.Detail, TextWrapping = TextWrapping.Wrap, LineHeight = 21,
                Margin = new Thickness(mark == null ? 0 : 19, 6, 0, 0), FontSize = 13 };
            detail.SetResourceReference(ForegroundProperty, "PaneSecondary");
            box.Children.Add(detail);
            var line = new Border { BorderThickness = new Thickness(0, 0, 0, 1), Child = box };
            line.SetResourceReference(Border.BorderBrushProperty, "PaneLine");
            submissionRows.Children.Add(line);
            return line;
        }

        private bool CurrentSubmission(Word.Document doc) => submissionReport != null && doc != null &&
            !string.IsNullOrEmpty(submissionIdentity) &&
            string.Equals(GetDocumentIdentitySafe(doc), submissionIdentity, StringComparison.OrdinalIgnoreCase);

        private void PackageAudit_Click(object sender, RoutedEventArgs args)
        {
            if (!IsIdle) return;
            try { new PackageAuditDialog(JournalStandards.Active(SettingsManager.Current), SettingsManager.Current.WhitelistAcronyms).ShowFor(this); }
            catch (Exception) { ShowToast("无法打开多文件核对，请稍后重试。"); }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Microsoft.Win32;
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

        private async void OpenSubmission_Click(object sender, RoutedEventArgs e)
        {
            await RunSubmissionAsync();
        }

        private async void BlindReview_Click(object sender, RoutedEventArgs e)
        {
            if (IsIdle) await RunSubmissionAsync();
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

        private void RefreshComparisonStatus()
        {
            bool changed = submissionComparison?.Count > 0;
            submissionStatus.Visibility = changed ? Visibility.Collapsed : Visibility.Visible;
            submissionStatus.Text = submissionReport.Captured.ToString("HH:mm:ss") +
                (submissionComparison == null ? " · 全稿快照" : " · 核验项无变化");
            btnSubmissionChanges.Visibility = changed ? Visibility.Visible : Visibility.Collapsed;
            if (!changed) return;
            btnSubmissionChanges.Content = ShowingChanges ? "返回全部项目" : $"查看 {submissionComparison.Count} 项变化";
            btnSubmissionChanges.ToolTip = submissionReport.Captured.ToString("HH:mm:ss") + " · 最近一次核验项目变化。导出只含当前完整清单。";
        }

        private void SubmissionChanges_Click(object sender, RoutedEventArgs e)
        {
            if (IsIdle && submissionComparison?.Count > 0)
                submissionGroup.SelectedIndex = ShowingChanges ? 0 : submissionGroup.Items.Count - 1;
        }

        private void FilterSubmission_Click(object sender, RoutedEventArgs e) => RenderSubmission();

        private void SubmissionGroup_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (!settingSubmissionFilters && !settingQueue && submissionReport != null) RenderSubmission();
        }

        private void RenderSubmission()
        {
            if (submissionReport == null) return;
            bool changes = ShowingChanges;
            if (changes && CheckingQueue) SetQueueMode(false);
            if (!CheckingQueue) submissionRows.Children.Clear();
            RefreshComparisonStatus();
            submissionPending.IsEnabled = !changes && !CheckingQueue;
            submissionPending.Visibility = changes || CheckingQueue ? Visibility.Collapsed : Visibility.Visible;
            bool pending = !changes && submissionPending.IsChecked == true;
            submissionScope.Text = changes ? "仅显示最近一次变化。未列出不代表已经修复。导出时保留当前全部项目。" :
                SubmissionReport.Scope + " 修改后请重新核验。";
            int groupIndex = submissionGroup.SelectedIndex - 1;
            submissionSummary.Text = changes ? submissionComparison.Summary : groupIndex >= 0 && groupIndex < submissionReport.Groups.Count ?
                SubmissionReport.Counts(submissionReport.Groups[groupIndex].Rows) : submissionReport.Summary;
            submissionSummary.Visibility = changes ? Visibility.Visible : Visibility.Collapsed;
            submissionLevels.Visibility = changes ? Visibility.Collapsed : Visibility.Visible;
            if (!changes) RefreshSeverityCounts(groupIndex);
            if (CheckingQueue)
            {
                RenderQueue();
                return;
            }
            foreach (var group in changes ? submissionComparison.Groups : submissionReport.Groups)
            {
                if (!changes && groupIndex >= 0 && (groupIndex >= submissionReport.Groups.Count ||
                    !ReferenceEquals(submissionReport.Groups[groupIndex], group))) continue;
                var rows = group.Rows.Where(row => !pending || row.Level != SubmissionLevel.Info)
                    .OrderBy(row => row.Level == SubmissionLevel.Attention ? 0 :
                        row.Level == SubmissionLevel.Info ? 2 : 1).ToList();
                if (rows.Count == 0) continue;
                submissionRows.Children.Add(SubmissionHeading(group.Name));
                foreach (var row in rows) AddSubmissionRow(row);
            }
            if (submissionRows.Children.Count == 0)
                submissionRows.Children.Add(new TextBlock { Text = submissionReport.Pending == 0 ?
                    "本次核验没有待办项。" : "本组没有待办项，可切换至全部项目。", Margin = new Thickness(0, 12, 0, 0) });
            submissionScroll.ScrollToTop();
        }

        private static TextBlock SubmissionHeading(string name)
        {
            var heading = new TextBlock { Text = name, FontWeight = FontWeights.SemiBold, FontSize = 13,
                Padding = new Thickness(9,8,9,8), Margin = new Thickness(0,16,0,0), TextWrapping = TextWrapping.Wrap };
            heading.SetResourceReference(ForegroundProperty, "PaneAccent");
            heading.SetResourceReference(TextBlock.BackgroundProperty, "PaneQuiet");
            return heading;
        }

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

        private void LocateSubmission_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || !((sender as Button)?.Tag is string target)) return;
            if (!TryLocateSubmission(target)) ShowToast("无法唯一定位，或文字已变化。请重新核验并对照原文。");
        }

        internal bool TryLocateSubmission(string target) => TryLocateVisibleText(target, CurrentSubmission, null);

        private bool TryLocateVisibleText(string target, Func<Word.Document, bool> isCurrent, string snapshot)
        {
            try
            {
                var doc = GetActiveDocument();
                if (!IsIdle || !isCurrent(doc) || string.IsNullOrWhiteSpace(target) || target.Length > 100) return false;
                var body = doc.Content.Duplicate;
                body.TextRetrievalMode.IncludeFieldCodes = false;
                body.TextRetrievalMode.IncludeHiddenText = false;
                string text = body.Text;
                if (snapshot != null && !string.Equals(snapshot, text, StringComparison.Ordinal)) return false;
                int offset = SubmissionReport.UniqueOffset(text, target);
                if (offset < 0) return false;
                int first = body.Start, last = body.End;
                // Field codes and hidden text change offsets. Accept a candidate only
                // if the live range itself is exactly the requested text.
                bool SelectAt(int start)
                {
                    if (start < first || start > last - target.Length) return false;
                    var range = doc.Range(start, start + target.Length);
                    range.TextRetrievalMode.IncludeFieldCodes = false;
                    range.TextRetrievalMode.IncludeHiddenText = false;
                    if (!InsideLiveScope(range) || !string.Equals(range.Text, target, StringComparison.Ordinal) ||
                        !isCurrent(GetActiveDocument())) return false;
                    range.Select();
                    return true;
                }
                // Try both edges first. A field or hidden run on only one side
                // shifts just one coordinate. SelectAt still validates the live range.
                int left = first + offset, right = last - (text.Length - offset);
                bool nearerStart = offset <= text.Length - offset;
                if (SelectAt(nearerStart ? left : right) ||
                    (left != right && SelectAt(nearerStart ? right : left))) return true;
                // Read the shorter side for headings near the bibliography. Bound
                // repeated COM transfers if an unusually long story has many fields.
                int remaining = text.Length - offset;
                if (Math.Min(remaining, offset) > 300000) return false;
                // Find the last prefix before this visible character. No global Word Find state changes.
                int lo = first, hi = last;
                while (lo + 1 < hi)
                {
                    int mid = lo + (hi - lo) / 2;
                    bool useTail = remaining < offset;
                    if (useTail) body.SetRange(mid, last);
                    else body.SetRange(first, mid);
                    int length = (body.Text ?? "").Length;
                    if (useTail ? length >= remaining : length <= offset) lo = mid;
                    else hi = mid;
                }
                return SelectAt(lo);
            }
            catch (Exception) { return false; }
        }

        private async void SubmissionReview_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            if (selectionSession != null)
            {
                ShowToast("当前仅校对选区。请在结果页返回全文后再检查。");
                return;
            }
            string module = (sender as Button)?.Tag as string;
            if (module != "all" && module != "consistency") return;
            ShowPanel("active");
            txtTitleText.Text = module == "all" ? "全文校对" : DiagnosticModuleRegistry.GetDisplayName(module);
            await RunScanCoreAsync(module, false, null, refreshMarkers: false);
        }

        internal async Task<bool> ExportCurrentSubmissionAsync(string path)
        {
            if (!IsIdle || submissionReport == null || !CurrentSubmission(GetActiveDocument()) ||
                string.IsNullOrEmpty(path) || !path.EndsWith(".html", StringComparison.OrdinalIgnoreCase)) return false;
            return await RefreshSubmissionAsync(path);
        }

        private async void ExportSubmission_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || submissionReport == null) return;
            try
            {
                var snapshot = submissionReport;
                var picker = new SaveFileDialog { Title = "导出完整投稿核验快照", Filter = "HTML 清单 (*.html)|*.html",
                    DefaultExt = ".html", FileName = "投稿核验-" + snapshot.Captured.ToString("yyyyMMdd-HHmmss") + ".html",
                    AddExtension = true, OverwritePrompt = true };
                if (picker.ShowDialog() != true) return;
                if (!ReferenceEquals(snapshot, submissionReport) || !CurrentSubmission(GetActiveDocument()) || !IsIdle)
                {
                    ShowToast("文档已变化，请重新核验。");
                    return;
                }
                if (!picker.FileName.EndsWith(".html", StringComparison.OrdinalIgnoreCase))
                {
                    ShowToast("请使用 .html 文件名。");
                    return;
                }
                if (await ExportCurrentSubmissionAsync(picker.FileName))
                    ShowToast("已复核并导出全部核验项目。");
            }
            catch (Exception ex) { ShowToast("无法导出清单。" + ex.Message); }
        }
    }
}

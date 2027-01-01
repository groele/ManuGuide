using System;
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

        private void SubmissionReview_Click(object sender, RoutedEventArgs e)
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
            RunUiAsync(() => RunScanCoreAsync(module, false, null, refreshMarkers: false));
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

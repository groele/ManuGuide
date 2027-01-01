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
    public partial class TaskPaneWPFControl
    {
        private void UpdatePendingCount() => RefreshReview();

        private void AddExclusion_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || panelActiveScan.Visibility != Visibility.Visible) return;
            if (!(sender is Button button) || !(button.Tag is IssueItem issue) ||
                !ReferenceEquals(button.DataContext, issue) || !issue.TryGetExclusion(out string word, out bool acronym) ||
                displayedReview?.Visible.Contains(issue) != true || !currentIssues.Contains(issue)) return;

            // Rows are recycled. Verify membership, the active document, and the original
            // span against the same snapshot before carrying any text into global settings.
            var snapshot = currentSnapshot;
            try
            {
                var doc = GetActiveDocument();
                if (!scanComplete || scanTruncated || snapshot?.FullText == null || issue.End > snapshot.FullText.Length ||
                    string.CompareOrdinal(snapshot.FullText, issue.Start, word, 0, word.Length) != 0 ||
                    !IsSnapshotForDocument(doc) || !DocumentStateManager.IsSnapshotCurrent(doc, snapshot, out _) ||
                    !ReferenceEquals(snapshot, currentSnapshot) || !IsIdle || !ScopeAllowsAction(doc, issue))
                {
                    ShowToast("请先重新扫描当前稿件，再加入排除词。");
                    return;
                }
            }
            catch (Exception)
            {
                ShowToast("无法核对建议来源。请重新扫描当前稿件。");
                return;
            }

            ShowPanel("rules");
            if (ManagingBackups) return;
            if (settingsConflict || settingsDraft == null)
            {
                ShowToast("设置已更新，请先核对已有草稿，再加入排除词。");
                return;
            }
            var field = acronym ? txtWhitelistAcronyms : txtWhitelistCasing;
            // The settings page may just have become visible. Initialize the WPF editor
            // before opening the undo unit, including on its first visit in a new pane.
            panelRules.UpdateLayout();
            field.Focus();
            bool added = InsertExclusion(field, word);
            field.BringIntoView();
            ShowToast(added ? "已加入设置草稿。Ctrl+Z 可撤销，保存后对所有稿件生效。" :
                "该词已在排除词列表中，未重复添加。");
        }

        internal static bool InsertExclusion(TextBox field, string word)
        {
            string text = field.Text;
            int offset = 0;
            foreach (string entry in text.Split(','))
            {
                if (string.Equals(entry.Trim(), word, StringComparison.OrdinalIgnoreCase))
                {
                    field.Select(offset + entry.Length - entry.TrimStart().Length, word.Length);
                    return false;
                }
                offset += entry.Length + 1;
            }

            // Preserve the exact draft and its undo history, including trailing spaces.
            string trimmed = text.TrimEnd();
            string delimiter = trimmed.Length == 0 ? "" : trimmed.EndsWith(",", StringComparison.Ordinal)
                ? (trimmed.Length == text.Length ? " " : "") : ", ";
            field.BeginChange();
            try
            {
                field.Select(text.Length, 0);
                field.SelectedText = delimiter + word;
            }
            finally { field.EndChange(); }
            field.Select(text.Length + delimiter.Length, word.Length);
            return true;
        }

        private void OpenBackupFolder_Click(object sender, RoutedEventArgs e) => OpenCurrentBackupDirectory();

        // A preview is neither a review plan nor permission to edit. Never
        // sort the accumulating document after each background notification.

        private ReviewFilter SelectedReviewFilter => (ReviewFilter)Math.Max(0, cmbIssueState.SelectedIndex);

        private void UpdateFilterHint()
        {
            bool empty = string.IsNullOrEmpty(txtIssueFilter.Text);
            filterHint.Visibility = empty ? Visibility.Visible : Visibility.Collapsed;
            btnClearFilter.Visibility = empty ? Visibility.Collapsed : Visibility.Visible;
        }

        private void ClearFilter_Click(object sender, RoutedEventArgs e) => txtIssueFilter.Clear();

        private void IssueFilter_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (updatingFilter || filterHint == null || btnClearFilter == null) return;
            UpdateFilterHint();
            if (IsIdle && displayedReview != null) RefreshReview();
        }

        private void IssueState_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (!updatingFilter && IsIdle && displayedReview != null) RefreshReview();
        }

        private void RefreshReview()
        {
            if (reviewIndex == null || !reviewIndex.Matches(currentIssues))
                reviewIndex = new ReviewPlan.Index(currentIssues);
            var plan = ReviewPlan.FromIndex(reviewIndex, txtIssueFilter.Text, SelectedReviewFilter,
                SelectedRuleId, ActiveScope, chkDocumentOrder.IsChecked == true);
            displayedReview = plan;
            foreach (var row in plan.Visible) row.HasBatchConflict = plan.Conflicts.Contains(row);
            var previous = itemsIssueList.SelectedItem as IssueItem;
            int previousIndex = itemsIssueList.SelectedIndex;
            if (!UpdateVisibleRows(itemsIssueList.ItemsSource as System.Collections.ObjectModel.ObservableCollection<IssueItem>,
                plan.Visible))
                itemsIssueList.ItemsSource = new System.Collections.ObjectModel.ObservableCollection<IssueItem>(plan.Visible);
            if (previousIndex >= 0 && plan.Visible.Count > 0)
            {
                int position = plan.Visible.IndexOf(previous);
                int selected = position >= 0 ? position : Math.Min(previousIndex, plan.Visible.Count - 1);
                if (itemsIssueList.SelectedIndex != selected)
                {
                    itemsIssueList.SelectedIndex = selected;
                    itemsIssueList.ScrollIntoView(itemsIssueList.SelectedItem);
                }
            }
            tabAll.Content = $"全部 {plan.AvailableCount}";
            tabAuto.Content = $"可修复 {plan.AutomaticCount}";
            tabManual.Content = $"需确认 {plan.AvailableCount - plan.FixedCount - plan.AutomaticCount}";
            tabDone.Content = $"已修复 {plan.FixedCount}";
            btnResetFilters.Visibility = plan.Filtered ? Visibility.Visible : Visibility.Collapsed;
            txtReviewSummary.Text = plan.ConflictCount > 0 ? $"{plan.ConflictCount} 条重叠建议需确认" :
                plan.Filtered ? $"显示 {plan.Visible.Count} / {plan.ScopeCount} 条" : "";
            if (OfferBatchRefresh)
                txtReviewSummary.Text = "点「批量修复」重新检查并预览，确认后才会修改。" +
                    (ignoredSuggestions.Count > 0 ? "重新检查会重置忽略项。" : "");
            else if (CanPreviewBatch && plan.Confirmable.Count > 0)
                txtReviewSummary.Text = $"{plan.Confirmable.Count} 处需确认，标题默认保留。可在批量修复中查看。";
            else if (!scanComplete || scanTruncated || currentSnapshot == null)
                txtReviewSummary.Text = scanTruncated ? "结果已截断，请缩小范围。" : "继续批量处理前请重新扫描。";
            panelReviewNotes.Visibility = string.IsNullOrEmpty(txtReviewSummary.Text) && ScopedIgnoredCount == 0 && manuscriptIgnoreEntryCount == 0
                ? Visibility.Collapsed : Visibility.Visible;
            emptyScanState.Visibility = plan.Visible.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            emptyReviewTitle.Text = scanTruncated ? "结果不完整" : plan.Filtered ? "没有符合条件的建议" :
                !scanComplete ? "当前没有可显示的结果" : "未发现待处理问题";
            emptyReviewHint.Text = scanTruncated ? "建议已达上限，请缩小选区或分专项检查。" : plan.Filtered ? "请更换关键词或点击「清空筛选」。" :
                !scanComplete ? "请查看底部状态并重新扫描。" : "文档内容变化后可重新扫描。";
            UpdateReviewControls();
        }

        private bool CanPreviewBatch => scanComplete && !scanTruncated && currentSnapshot?.IsComplete == true &&
            displayedReview != null && displayedReview.Visible.Count > 0;
        private bool NeedsBatchRefresh => displayedReview != null && !scanTruncated &&
            !string.IsNullOrEmpty(currentModuleType) && currentModuleType != "consistency" &&
            (!scanComplete || currentSnapshot?.IsComplete != true);
        private bool OfferBatchRefresh => NeedsBatchRefresh &&
            (displayedReview.Changes.Count > 0 || displayedReview.Confirmable.Count > 0);
        private bool CanBatchRepair => CanPreviewBatch && displayedReview.Changes.Count > 0;

        private void UpdateReviewControls()
        {
            if (operations.IsClosed) return;
            bool idle = IsIdle;
            panelRules.IsEnabled = panelKeyword.IsEnabled = itemsIssueList.IsEnabled = idle;
            UpdateResultsShortcut();
            panelLanguage.IsEnabled = panelScience.IsEnabled = panelRepairs.IsEnabled = idle;
            panelStatistics.IsEnabled = panelFigures.IsEnabled = idle;
            btnReviewScope.IsEnabled = chkDocumentOrder.IsEnabled = btnResetFilters.IsEnabled = idle && displayedReview != null;
            btnReviewScope.Content = ActiveScope == null ? "仅看选区" : "仅选区 · 返回全文";
            btnReviewScope.ToolTip = ActiveScope == null ? "在 Word 中选择正文，再点此限定结果范围。" :
                "当前仅处理原选区内的完整建议。点击恢复全文，保留关键词和规则。";
            if (currentModuleType == SelectionCleanupModule)
            {
                btnReviewScope.Content = "仅原选区";
                btnReviewScope.ToolTip = "整理仅处理原选区。更换范围请在正文重新选择并启动整理。";
                btnReviewScope.IsEnabled = false;
            }
            btnReviewOptions.IsEnabled = idle && displayedReview != null;
            btnNextIssue.IsEnabled = btnPreviousIssue.IsEnabled = btnReviewOptions.IsEnabled && itemsIssueList.Items.Count > 0;
            panelFormat.IsEnabled = panelJournal.IsEnabled = idle;
            UpdateIssuePosition();
            btnResume.Visibility = displayedReview != null ? Visibility.Visible : Visibility.Collapsed;
            panelOverview.IsEnabled = idle;
            txtIssueFilter.IsEnabled = cmbIssueRule.IsEnabled = cmbIssueState.IsEnabled = btnClearFilter.IsEnabled = idle;
            int restorable = ScopedIgnoredCount;
            btnRestoreIgnored.Visibility = restorable > 0 ? Visibility.Visible : Visibility.Collapsed;
            btnRestoreIgnored.IsEnabled = idle && restorable > 0;
            btnRestoreIgnored.Content = "恢复忽略 (" + restorable + ")";
            btnClearManuscriptIgnored.Visibility = manuscriptIgnoreEntryCount > 0 ? Visibility.Visible : Visibility.Collapsed;
            btnClearManuscriptIgnored.IsEnabled = idle && manuscriptIgnoreEntryCount > 0;
            if (manuscriptIgnoreEntryCount == 0) panelManuscriptIgnoredDrawer.Visibility = Visibility.Collapsed;
            btnClearManuscriptIgnored.Content = $"本稿忽略 ({manuscriptIgnoreEntryCount}) " +
                (panelManuscriptIgnoredDrawer.Visibility == Visibility.Visible ? "▴" : "▾");
            btnRescan.IsEnabled = idle && !string.IsNullOrEmpty(currentModuleType);
            btnExportReview.IsEnabled = idle && displayedReview != null && displayedReview.Visible.Count > 0;
            btnRefreshBatch.Visibility = OfferBatchRefresh ? Visibility.Visible : Visibility.Collapsed;
            btnRefreshBatch.IsEnabled = idle && OfferBatchRefresh;
            int candidates = CanPreviewBatch ? displayedReview.Changes.Count + displayedReview.Confirmable.Count : 0;
            bool explainOnly = CanPreviewBatch && candidates == 0;
            btnBatchReason.Visibility = explainOnly ? Visibility.Visible : Visibility.Collapsed;
            btnBatchReason.IsEnabled = idle && explainOnly;
            btnFixAllModule.Visibility = currentModuleType == "consistency" || OfferBatchRefresh || explainOnly
                ? Visibility.Collapsed : Visibility.Visible;
            btnFixAllModule.Content = candidates > 0 ? $"批量修复 ({candidates})…" : "批量修复";
            btnFixAllModule.ToolTip = candidates > 0
                ? $"预览当前范围。正文可自动修复 {displayedReview.Changes.Count} 处，另有 {displayedReview.Confirmable.Count} 处需确认。"
                : "检查完成后可按原文和建议分组修复。";
            btnFixAllModule.IsEnabled = idle && candidates > 0;
            if (panelRepairs.Visibility == Visibility.Visible) RefreshRepairPage();
            if (!IsCurrentWindow) return;
            EventBus.PublishReviewState(new ReviewState
            {
                Busy = !idle,
                CanExport = btnExportReview.IsEnabled,
                CanRescan = btnRescan.IsEnabled,
                CanFix = idle && CanBatchRepair,
                CanNavigate = idle && displayedReview != null && displayedReview.Visible.Count > 0,
                HasResults = displayedReview != null && currentIssues.Count > 0,
                CanRestoreIgnored = btnRestoreIgnored.IsEnabled,
                AutoOnly = SelectedReviewFilter == ReviewFilter.Automatic
            });
        }

        private void ReviewActions_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            // Reserve room for the filtered repair count and the rule picker.
            rescanLabel.Visibility = exportLabel.Visibility = e.NewSize.Width >= 340
                ? Visibility.Visible : Visibility.Collapsed;
        }

        private void Rescan_Click(object sender, RoutedEventArgs e)
        {
            if (IsIdle && !string.IsNullOrEmpty(currentModuleType))
                RunUiAsync(() => RunScanAsync(currentModuleType, true));
        }

        private async void ExportReview_Click(object sender, RoutedEventArgs e)
        {
            var plan = displayedReview;
            if (plan == null || plan.Visible.Count == 0 || !IsIdle) return;
            try
            {
                var dialog = new SaveFileDialog
                {
                    Filter = "HTML 校对清单|*.html",
                    DefaultExt = ".html", AddExtension = true, OverwritePrompt = true,
                    FileName = "ManuCheck-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".html",
                    Title = "保存筛选结果（包含原文片段）"
                };
                if (dialog.ShowDialog() != true || !ReferenceEquals(plan, displayedReview)) return;
                if (!string.Equals(Path.GetExtension(dialog.FileName), ".html", StringComparison.OrdinalIgnoreCase))
                    throw new IOException("请使用 .html 扩展名。");
                string state = scanTruncated ? "仅包含未被截断的结果" :
                    !scanComplete || currentSnapshot == null ? "当前列表，重新扫描后再批量处理" : "已完成扫描";
                string html = plan.ExportHtml(DiagnosticModuleRegistry.GetDisplayName(currentModuleType), state);
                string destination = dialog.FileName;
                byte[] payload = new System.Text.UTF8Encoding(false).GetBytes(html);
                await Task.Run(() => SettingsStore.WriteExport(destination, payload));
                ShowToast("已导出 " + plan.Visible.Count + " 条校对记录。");
            }
            catch (Exception error)
            {
                ShowNotice("无法保存清单。\n" + error.Message, "导出清单", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void IssueCard_MouseLeftButtonUp(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (!IsIdle) return;
            DependencyObject source = e.OriginalSource as DependencyObject;
            if (source is System.Windows.Documents.Run) source = (source as System.Windows.Documents.Run).Parent as DependencyObject;
            if (source != null && (source is System.Windows.Controls.Primitives.ButtonBase ||
                FindParent<System.Windows.Controls.Primitives.ButtonBase>(source) != null))
            {
                return;
            }

            FrameworkElement element = sender as FrameworkElement;
            IssueItem issue = element == null ? null : element.DataContext as IssueItem;
            if (issue == null)
            {
                return;
            }

            itemsIssueList.SelectedItem = issue;
            JumpToIssue(issue);
            e.Handled = true;
        }

        private void JumpToIssue(IssueItem issue) => LocateIssue(issue, false);

        private void LocateIssue(IssueItem issue, bool preserveFocus)
        {
            try
            {
                Word.Document doc = GetActiveDocument();
                if (doc == null) { ShowToast("未找到活动文档，请重新打开文档并扫描。"); return; }
                if (!IsResultForDocument(doc))
                {
                    ShowToast("该问题属于另一份文档，请重新扫描。");
                    return;
                }
                if (!ScopeAllowsAction(doc, issue)) return;
                Word.Range range = null;

                string bookmarkName = CorrectionTracker.CreateBookmarkName(issue.IssueId, issue.Type);
                if (!string.IsNullOrEmpty(bookmarkName) && doc.Bookmarks.Exists(bookmarkName))
                {
                    range = doc.Bookmarks[bookmarkName].Range;
                }
                else if (issue.Start >= 0 && issue.End > issue.Start && issue.End <= doc.Content.End)
                {
                    if (issue.IsFixed || (currentSnapshot == null && lastSingleEdit == null) ||
                        (lastSingleEdit != null && !lastSingleEdit.Matches(doc)) ||
                        (currentSnapshot != null && !DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out _)))
                    {
                        ShowToast("位置可能已变化，请重新扫描。");
                        return;
                    }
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

                if (range == null || !InsideLiveScope(range))
                {
                    ShowToast("原文定位已失效，请重新扫描。");
                    return;
                }

                string expected = issue.IsFixed ? issue.RecommendFix : issue.OriginalText;
                if (!DocumentScanContext.RangeTextMatches(range, expected))
                {
                    ShowToast("此处正文已有改动，请重新扫描。");
                    return;
                }
                range.Select();
                if (!preserveFocus && host == null) WordHost.Activate();
                if (!preserveFocus) ShowToast("已跳转到原文位置。");
            }
            catch
            {
                ShowToast("原文定位已失效，请重新扫描。");
            }
        }
    }
}

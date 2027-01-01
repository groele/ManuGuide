using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Media = System.Windows.Media;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        internal void OnReviewRequested(ReviewCommand command)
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

        internal void ShowReviewPanel()
        {
            Visibility = Visibility.Visible;
            if (displayedReview == null)
            {
                ShowPanel("overview");
                return;
            }
            ShowPanel("active");
            txtTitleText.Text = ReviewTitle;
        }

        internal async Task RunReviewCommandAsync(ReviewCommand command)
        {
            if (OpenGroup(command)) return;
            // A hidden results pane can be reopened while scanning. Leave its
            // current page, progress and cancellation controls intact.
            if (command == ReviewCommand.RevealPane || (command == ReviewCommand.Panel && !IsIdle))
            { RevealReview(); return; }
            if (command == ReviewCommand.Cancel) { CancelCurrentOperation_Click(null, null); return; }
            if (!IsIdle) return;
            switch (command)
            {
                case ReviewCommand.RefreshStatistics:
                case ReviewCommand.SelectionStats:
                case ReviewCommand.ChapterStats:
                case ReviewCommand.LengthGoal:
                case ReviewCommand.RefreshFigures:
                case ReviewCommand.CaptionIndex:
                case ReviewCommand.CrossLinks:
                case ReviewCommand.Literature:
                    await OpenInsightsAsync(command);
                    return;
            }
            if (command == ReviewCommand.FixVisible && ReturnToBatchPreview()) return;
            if (command == ReviewCommand.ExportSettings) { ExportSettings_Click(null, null); return; }
            if (command == ReviewCommand.Backups)
            {
                Visibility = Visibility.Visible;
                RevealPanel("rules");
                await ResumeTimelineAsync();
                return;
            }
            if (command == ReviewCommand.Formatting) { Visibility = Visibility.Visible; ShowPanel("format"); return; }
            if (command == ReviewCommand.Backup)
            {
                if (InTimeline && !LookingUp && !ManagingBackups && !ReadingBackup &&
                    historyPath != null && panelRules.IsVisible)
                {
                    await SaveFromHistoryAsync();
                    return;
                }
                // A ribbon backup is independent of the selected version. In
                // particular, do not close a note editor or a comparison.
                if (openModule != null) RevealPanel("rules");
                await CreateManualBackupAsync();
                return;
            }
            ShowReviewPanel();
            switch (command)
            {
                case ReviewCommand.Panel: return;
                case ReviewCommand.Rescan:
                    if (!btnRescan.IsEnabled) return;
                    ShowPanel("active");
                    txtTitleText.Text = ReviewTitle;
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
                    await OpenBatchPreviewAsync();
                    break;
            }
        }

        public static readonly DependencyProperty IsCurrentPageProperty = DependencyProperty.RegisterAttached(
            "IsCurrentPage", typeof(bool), typeof(TaskPaneWPFControl), new PropertyMetadata(false));

        public static bool GetIsCurrentPage(DependencyObject target) => (bool)target.GetValue(IsCurrentPageProperty);

        public static void SetIsCurrentPage(DependencyObject target, bool value) => target.SetValue(IsCurrentPageProperty, value);

        private void PreviousIssue_Click(object sender, RoutedEventArgs e) => MoveToFinding(-1);

        private void NextIssue_Click(object sender, RoutedEventArgs e) => MoveToFinding(1);

        private void IssuePosition_Changed(object sender, SelectionChangedEventArgs e) => UpdateIssuePosition();

        private void UpdateIssuePosition()
        {
            int count = itemsIssueList.Items.Count;
            txtPosition.Text = count == 0 ? "" : itemsIssueList.SelectedIndex < 0
                ? $"共 {count} 条" : $"{itemsIssueList.SelectedIndex + 1} / {count}";
        }

        private void Pane_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Handled || e.IsRepeat) return;
            if (!IsIdle)
            {
                if (e.Key == Key.Escape && Keyboard.Modifiers == ModifierKeys.None)
                {
                    CancelCurrentOperation_Click(null, e);
                    e.Handled = true;
                }
                return;
            }
            if (sender is ModulePane) return;
            if (panelSubmission.Visibility == Visibility.Visible)
            {
                HandleSubmissionKey(e);
                return;
            }
            if (panelActiveScan.Visibility != Visibility.Visible || displayedReview == null ||
                cmbIssueRule.IsDropDownOpen || reviewOptions.IsOpen) return;
            var modifiers = Keyboard.Modifiers;
            if (e.Key == Key.F && modifiers == ModifierKeys.Control)
            {
                txtIssueFilter.Focus();
                txtIssueFilter.SelectAll();
            }
            else if (e.Key == Key.F8 && modifiers == ModifierKeys.Control)
                MoveToPending();
            else if (e.Key == Key.Enter && (e.OriginalSource is ListBoxItem || e.OriginalSource == itemsIssueList) &&
                itemsIssueList.IsKeyboardFocusWithin &&
                (modifiers == ModifierKeys.Control || modifiers == (ModifierKeys.Control | ModifierKeys.Shift)))
                ProcessSelectedIssue((modifiers & ModifierKeys.Shift) != 0);
            else if (e.Key == Key.F8 && (modifiers == ModifierKeys.None || modifiers == ModifierKeys.Shift))
                MoveToFinding(modifiers == ModifierKeys.Shift ? -1 : 1);
            else if (e.Key == Key.Enter && modifiers == ModifierKeys.None &&
                (e.OriginalSource is ListBoxItem || e.OriginalSource == itemsIssueList) &&
                itemsIssueList.IsKeyboardFocusWithin && itemsIssueList.SelectedItem is IssueItem selected)
                JumpToIssue(selected);
            else return;
            e.Handled = true;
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
            LocateIssue(item, IsKeyboardFocusWithin);
        }

        private void RememberBackup(Word.Document doc, string path)
        {
            lastBackupFile = path;
            NotifyTimelineBackup();
            btnOpenBackup.Tag = path;
            btnOpenBackup.ToolTip = path;
            btnOpenBackup.Visibility = Visibility.Visible;
        }

        private async Task<string> CreateManualBackupAsync()
        {
            Word.Document doc = GetActiveDocument();
            if (doc == null) { ShowToast("请先打开要备份的文档。"); return null; }
            OperationCoordinator.Lease operation = null;
            try
            {
                operation = await BeginOperationAsync(doc, OperationKind.Backup);
                progressAudit.IsIndeterminate = true;
                txtFooterStatus.Text = "正在创建文档副本…";
                await YieldToWordUiAsync(operation.Token);
                EnsureOperationDocumentIsActive(doc, operation.Token);
                string path = await DocumentBackupService.CreateAsync(new DocumentBackupService.WordSource(doc),
                    TimelineDirectory, operation.Token, preserveOriginal: true);
                EnsureOperationDocumentIsActive(doc, operation.Token);
                RememberBackup(doc, path);
                txtFooterStatus.Text = "已单独保存副本，原稿未被改写。";
                ShowToast("备份完成。可从「恢复时间线」查看。");
                return path;
            }
            catch (OperationCanceledException) { if (operation?.CanReport == true) txtFooterStatus.Text = "已停止备份。"; }
            catch (Exception error)
            {
                if (operation?.CanReport == false) return null;
                txtFooterStatus.Text = "未能完成手动备份。";
                ShowNotice(error.Message, "备份未完成", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            finally { EndOperation(operation); }
            return null;
        }

        private BackupFolders CurrentBackupFolders()
        {
            string path = host == null && Globals.ThisAddIn == null ? null : GetActiveDocument()?.FullName;
            if (string.IsNullOrWhiteSpace(path) ||
                (!DocumentBackupService.IsCloudPath(path) && !Path.IsPathRooted(path))) return null;
            return BackupIdentity.Resolve(path, TimelineDirectory).Folders;
        }

        internal void OpenCurrentBackupDirectory() => OpenBackupDirectory(null);

        private void OpenBackupDirectory(string displayedHome)
        {
            try
            {
                // Resolve again after a possible Save As or window switch. The UI path is never a launch target.
                var folders = CurrentBackupFolders();
                if (displayedHome != null &&
                    !string.Equals(displayedHome, folders?.Home, StringComparison.OrdinalIgnoreCase))
                {
                    LoadTimedBackup();
                    ShowToast("当前稿件已切换，请确认新的备份位置。");
                    return;
                }
                if (folders == null) { ShowToast("请先打开并保存稿件。"); return; }
                if (!folders.IsAvailable())
                {
                    ShowNotice("本稿尚无备份目录。选择「保存副本」后即可查看。", "备份位置",
                        MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }
                folders.RequireOwner();
                Process.Start(new ProcessStartInfo { FileName = folders.Home, UseShellExecute = true });
            }
            catch (Exception ex)
            {
                ShowNotice(ex.Message, "无法打开本稿备份目录", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private readonly Stack<IssueItem> ignoredSuggestions = new Stack<IssueItem>();

        private int persistentIgnoredCount;

        private int manuscriptIgnoreEntryCount;

        private string activeIgnoreDocPath;

        private string activeIgnoreRecoveryDir;

        private void BackToReview_Click(object sender, RoutedEventArgs e) => ShowReviewPanel();

        private int ScopedIgnoredCount => ActiveScope == null ? ignoredSuggestions.Count : ignoredSuggestions.Count(ActiveScope.Contains);

        // A frozen image can be safely shared across pane instances and Word windows.
        private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, BitmapImage> HomeIcons =
            new System.Collections.Concurrent.ConcurrentDictionary<string, BitmapImage>(StringComparer.Ordinal);

        // Reuse the alpha silhouette of the native artwork against dark or high-contrast surfaces.
        private static readonly System.Collections.Concurrent.ConcurrentDictionary<Tuple<string, Media.Color>, Media.ImageSource>
            TintedIcons = new System.Collections.Concurrent.ConcurrentDictionary<Tuple<string, Media.Color>, Media.ImageSource>();

        private void GoHome_Click(object sender, RoutedEventArgs e)
        {
            if (IsIdle) ShowPanel("overview");
        }

        private void Search_KeyDown(object sender, KeyEventArgs e)
        {
            if (!IsIdle || displayedReview == null || e.IsRepeat) return;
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

        private void RestoreIgnored_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || ignoredSuggestions.Count == 0 ||
                !IsResultForDocument(GetActiveDocument())) return;
            if (ScopedIgnoredCount == 0) return;
            var outside = new Stack<IssueItem>();
            while (ActiveScope != null && !ActiveScope.Contains(ignoredSuggestions.Peek()))
                outside.Push(ignoredSuggestions.Pop());
            var item = ignoredSuggestions.Pop();
            while (outside.Count > 0) ignoredSuggestions.Push(outside.Pop());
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
            var options = currentIssues.Where(i => i != null && (ActiveScope == null || ActiveScope.Contains(i)) && !string.IsNullOrEmpty(i.RuleId))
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
            if (!IsIdle) return;
            updatingFilter = true;
            try { txtIssueFilter.Clear(); cmbIssueState.SelectedIndex = 0; cmbIssueRule.SelectedIndex = 0; }
            finally { updatingFilter = false; }
            UpdateFilterHint();
            RefreshReview();
        }
    }
}

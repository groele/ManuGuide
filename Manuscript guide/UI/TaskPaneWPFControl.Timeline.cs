using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using Manuscript_guide.Services;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private string historyPath, anchorPath, restoredFile, interruptedSource;

        internal string TimelineDirectory { get; set; } = DocumentBackupService.RecoveryDirectory;

        private IReadOnlyList<BackupEntry> allBackups = Array.Empty<BackupEntry>();

        private bool updatingList, hasNewBackup;

        private bool LookingUp => historyPath != null && historyPath != anchorPath;

        private bool ReadingBackup => comparison != null || historyPreview.Visibility == Visibility.Visible;

        private string FilterKind => (historyFilter.SelectedItem as ComboBoxItem)?.Tag as string;

        private ManuscriptComparison comparison;

        private int changeIndex;

        private BackupEntry SelectedBackup => historyList.SelectedItem as BackupEntry;

        private bool InTimeline => timeline.Visibility == Visibility.Visible;

        private (string Source, string Kind, string Selected, string Target) closedTimeline;

        private void CloseTimeline()
        {
            if (!InTimeline) return;
            // Retain only the current manuscript's list position. Never carry
            // over an old-path lookup, preview text or a stale backup object.
            closedTimeline = LookingUp || historyPath == null ? default :
                (historyPath, FilterKind, SelectedBackup?.FileName, (compareTarget.SelectedItem as BackupEntry)?.FileName);
            timeline.Visibility = Visibility.Collapsed;
            settingsBody.Visibility = settingsActions.Visibility = Visibility.Visible;
            ResetHistory();
        }

        private void ResetHistory()
        {
            EndManagement();
            allBackups = Array.Empty<BackupEntry>();
            historyList.ItemsSource = null;
            compareTarget.ItemsSource = null;
            historyFilter.Items.Clear();
            historyPath = anchorPath = restoredFile = interruptedSource = null;
            hasNewBackup = false;
            historyEmpty.Visibility = Visibility.Collapsed;
            historySource.Text = "";
            historySource.ToolTip = null;
            historyProject.Visibility = Visibility.Collapsed;
            historyProject.Text = "";
            historyProject.ToolTip = null;
            lookupBackups.Content = "按原路径查找…";
            historyFolder.IsEnabled = true;
            saveFromHistory.IsEnabled = false;
            ClearComparison();
        }

        private void TimelineBack_Click(object sender, RoutedEventArgs e)
        {
            if (ManagingBackups) { CancelManagement_Click(sender, e); return; }
            if (ReadingBackup) { ClearComparison(); historyList.Focus(); }
            else CloseTimeline();
        }

        private async void OpenTimeline_Click(object sender, RoutedEventArgs e) => await OpenTimelineAsync();

        private async Task ResumeTimelineAsync()
        {
            if (!IsIdle) return;
            if (InTimeline && historyPath != null && MatchesActiveManuscript())
            {
                // An existing timeline may show a draft, a comparison or an
                // explicitly chosen old path. F5 remains the refresh command.
                if (ManagingBackups)
                    ShowToast("当前操作已保留。完成后或点击“返回”即可查看时间线。");
                else if (!ReadingBackup) historyList.Focus();
                return;
            }
            await OpenTimelineAsync();
        }

        private async void LookupBackups_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            if (LookingUp) { await OpenTimelineAsync(); return; }
            try
            {
                var picker = new OpenFileDialog
                {
                    Title = "选择或输入稿件原来的完整路径（文件可以已移动或删除）",
                    FileName = interruptedSource ?? "",
                    Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx",
                    CheckFileExists = false, CheckPathExists = false, RestoreDirectory = true
                };
                if (picker.ShowDialog() == true) await OpenTimelineAsync(picker.FileName);
            }
            catch (Exception ex) { historyStatus.Text = "无法选择原路径。" + ex.Message; }
        }

        private async void RefreshTimeline_Click(object sender, RoutedEventArgs e) => await RefreshTimelineAsync();

        internal async Task RefreshTimelineAsync()
        {
            if (!IsIdle || ManagingBackups) return;
            if (comparison != null) await CompareBackupAsync(true);
            else if (ReadingBackup) await PreviewBackupAsync(true);
            else await OpenTimelineAsync(LookingUp ? historyPath : null, refresh: true);
        }

        internal async Task OpenTimelineAsync(string lookup = null, bool refresh = false, string select = null,
            string cleanupReport = null, bool points = false)
        {
            if (!IsIdle || ManagingBackups) return;
            bool resume = !InTimeline && lookup == null && !points && select == null && closedTimeline.Source != null;
            settingsBody.Visibility = settingsActions.Visibility = Visibility.Collapsed;
            timeline.Visibility = Visibility.Visible;
            string previousPath = resume ? closedTimeline.Source : historyPath;
            string prior = resume ? closedTimeline.Selected : SelectedBackup?.FileName;
            string target = resume ? closedTimeline.Target : (compareTarget.SelectedItem as BackupEntry)?.FileName;
            string kind = resume ? closedTimeline.Kind : FilterKind;
            closedTimeline = default;
            if (!refresh) ResetHistory();
            string path = null, name = null, origin = null, interrupted = null;
            BackupFolders folders = null;
            await TimelineWork("正在读取备份…", (doc, token) =>
            {
                anchorPath = doc.FullName;
                if (lookup == null && (string.IsNullOrEmpty(doc.Path) || !doc.Name.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("请先保存为 DOCX，或按原路径查找已有备份。");
                path = lookup == null || lookup.Equals(anchorPath, StringComparison.OrdinalIgnoreCase) ? anchorPath : lookup;
                bool activePath = path == anchorPath;
                name = activePath ? doc.Name : Path.GetFileName(path);
                return Task.Run(() =>
                {
                    var identity = BackupIdentity.Resolve(path, TimelineDirectory);
                    if (activePath && (interrupted = BackupIdentity.Transfer.InterruptedSource(identity)) != null)
                        return Array.Empty<BackupEntry>();
                    origin = identity.PreviousPath;
                    folders = identity.Folders;
                    var history = BackupTimeline.List(path, TimelineDirectory, token);
                    if (lookup == null && (origin != null || history.Count > 0)) identity.Remember();
                    return history;
                }, token);
            }, entries =>
            {
                if (interrupted != null)
                {
                    string active = anchorPath;
                    ResetHistory();
                    anchorPath = active;
                    interruptedSource = interrupted;
                    historySource.Text = name;
                    historySource.ToolTip = path;
                    historyEmpty.Visibility = Visibility.Visible;
                    historyEmptyTitle.Text = "上次接续未完成";
                    historyEmptyHint.Text = "原备份仍保留在原位置。点击“按原路径查找…”，核对已填入的路径，再选“检查与接续”。";
                    historyStatus.Text = "已暂停关联，请勿手动删除登记文件。";
                    historyFolder.IsEnabled = false;
                    return;
                }
                interruptedSource = null;
                historyPath = path;
                ShowHistorySource(name, historyPath, origin, folders);
                lookupBackups.Content = LookingUp ? "返回当前稿件" : "按原路径查找…";
                saveFromHistory.IsEnabled = !LookingUp;
                bool keep = (refresh || resume) && historyPath == previousPath;
                BindHistory(entries, keep ? prior : select, keep ? target : null, points ? PointsFilter : keep ? kind : null);
                if (origin != null && !keep && SelectedBackup != null)
                    historyStatus.Text = "已识别移动或改名的稿件，包含原路径的备份。";
                if (cleanupReport != null) historyStatus.Text = cleanupReport +
                    (SelectedBackup == null && entries.Count != 0 ? "请重新选择备份。" : "");
            });
        }

        internal void ShowHistorySource(string name, string path, string origin, BackupFolders folders)
        {
            historySource.Text = name;
            historySource.ToolTip = path + (origin == null ? "" : "\n已关联原路径 " + origin);
            historyProject.Text = folders.ProjectCaption;
            historyProject.ToolTip = folders.Home;
            historyProject.Visibility = Visibility.Visible;
        }

        internal void BindHistory(IReadOnlyList<BackupEntry> entries, string prior, string target = null, string kind = null)
        {
            hasNewBackup = false;
            allBackups = entries;
            updatingList = true;
            try
            {
                historyFilter.Items.Clear();
                historyFilter.Items.Add(new ComboBoxItem { Content = $"全部备份 ({entries.Count})" });
                historyFilter.SelectedIndex = 0;
                int pinned = entries.Count(x => x.Pinned);
                if (pinned > 0)
                {
                    historyFilter.Items.Add(new ComboBoxItem { Content = $"已固定 ({pinned})", Tag = PinnedFilter });
                    if (kind == PinnedFilter) historyFilter.SelectedIndex = 1;
                }
                int count = entries.Count(x => x.IsRecoveryPoint);
                if (count > 0 || kind == PointsFilter)
                {
                    var item = new ComboBoxItem { Content = $"{PointsFilter} ({count})", Tag = PointsFilter };
                    historyFilter.Items.Add(item);
                    if (kind == PointsFilter) historyFilter.SelectedItem = item;
                }
                foreach (var group in entries.GroupBy(x => x.Kind))
                {
                    var item = new ComboBoxItem { Tag = group.Key, Content = $"{group.Key} ({group.Count()})" };
                    historyFilter.Items.Add(item);
                    if (group.Key == kind) historyFilter.SelectedItem = item;
                }
            }
            finally { updatingList = false; }
            ApplyHistoryFilter(prior, target);
        }

        private void HistoryFilter_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (updatingList || historyFilter.SelectedIndex < 0) return;
            var selected = SelectedBackup;
            ApplyHistoryFilter(selected != null && MatchesFilter(selected, FilterKind) ? selected.FileName : null,
                (compareTarget.SelectedItem as BackupEntry)?.FileName);
        }

        private static bool MatchesFilter(BackupEntry item, string kind) =>
            kind == null || (kind == PinnedFilter ? item.Pinned : kind == PointsFilter ? item.IsRecoveryPoint : item.Kind == kind);

        private void ApplyHistoryFilter(string prior, string target)
        {
            var kind = FilterKind;
            var entries = allBackups.Where(x => MatchesFilter(x, kind)).ToList();
            historyList.ItemsSource = entries;
            historyEmpty.Visibility = entries.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            historyEmptyTitle.Text = kind == PointsFilter ? "暂无操作恢复点" : "未找到备份";
            historyEmptyHint.Text = kind == PointsFilter ? PointSummary() :
                LookingUp ? "请核对原文件名和目录，确认备份仍保存在本机。" : "点“保存副本”开始，或返回设置开启定时备份。";
            historyList.SelectedItem = prior == null ? entries.FirstOrDefault() : entries.FirstOrDefault(x => x.FileName == prior);
            if (SelectedBackup != null) historyList.ScrollIntoView(SelectedBackup);
            if (target != null && target != SelectedBackup?.FileName)
                compareTarget.SelectedItem = allBackups.FirstOrDefault(x => x.FileName == target);
            ClearComparison();
            if (prior != null && SelectedBackup == null)
                historyStatus.Text = "原来选中的备份已移走或过期，请重新选择。";
            else if (target != null && compareTarget.SelectedIndex < 0)
                historyStatus.Text = "原比较对象已不可用，请重新选择。";
        }

        private async void TimelineSave_Click(object sender, RoutedEventArgs e) => await SaveFromHistoryAsync();

        internal async Task SaveFromHistoryAsync()
        {
            if (!IsIdle || LookingUp || ManagingBackups || !MatchesActiveManuscript()) return;
            var path = await CreateManualBackupAsync();
            if (path != null && InTimeline && IsCurrentWindow)
                await OpenTimelineAsync(refresh: FilterKind != null, select: path);
        }

        internal void CheckTimelineSource(string path)
        {
            if (!InTimeline || anchorPath == null || anchorPath == path) return;
            ResetHistory();
            historyStatus.Text = "当前稿件路径已改变，请刷新时间线。";
        }

        private bool MatchesActiveManuscript()
        {
            string active = null;
            try { active = GetActiveDocument()?.FullName; }
            catch (System.Runtime.InteropServices.COMException) { }
            CheckTimelineSource(active);
            return active != null && anchorPath == active;
        }

        internal void NotifyTimelineBackup()
        {
            if (!InTimeline || LookingUp || historyPath == null) return;
            hasNewBackup = true;
            if (!ReadingBackup) refreshHistory.Content = "有新备份";
        }

        private async void HistoryList_DoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (!IsIdle || e.ChangedButton != MouseButton.Left || !(e.OriginalSource is DependencyObject item) ||
                ItemsControl.ContainerFromElement(historyList, item) == null) return;
            e.Handled = true;
            await PreviewBackupAsync();
        }

        private async void Timeline_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Handled || !IsIdle || e.IsRepeat || Keyboard.Modifiers != ModifierKeys.None ||
                historyFilter.IsDropDownOpen || compareTarget.IsDropDownOpen) return;
            if (e.Key == Key.Escape) { e.Handled = true; TimelineBack_Click(sender, e); }
            else if (e.Key == Key.F5) { e.Handled = true; await RefreshTimelineAsync(); }
            else if (e.Key == Key.Enter && historyList.IsKeyboardFocusWithin)
            { e.Handled = true; await PreviewBackupAsync(); }
        }

        private async Task TimelineWork<T>(string message, Func<Word.Document, CancellationToken, Task<T>> start, Action<T> done)
        {
            if (!IsIdle) { historyStatus.Text = "请等待当前操作完成。"; return; }
            OperationCoordinator.Lease lease = null;
            var restoreFooter = CaptureReviewFooter();
            bool hadFocus = timeline.IsKeyboardFocusWithin;
            try
            {
                var doc = host == null ? null : GetActiveDocument();
                if (doc == null || (anchorPath != null && anchorPath != doc.FullName))
                {
                    ResetHistory();
                    throw new InvalidOperationException("当前稿件已切换，请刷新时间线。");
                }
                timeline.IsEnabled = false;
                lease = await BeginOperationAsync(doc, OperationKind.CompareFiles);
                historyStatus.Text = txtFooterStatus.Text = message;
                progressAudit.IsIndeterminate = true;
                var result = await start(doc, lease.Token);
                EnsureOperationDocumentIsActive(doc, (result is BackupSpace.Result || result is BackupIdentity.Transfer) && lease.CanReport ?
                    CancellationToken.None : lease.Token);
                if (InTimeline && anchorPath == doc.FullName) done(result);
                else if (InTimeline) historyStatus.Text = "稿件路径已变更，请刷新时间线。";
            }
            catch (OperationCanceledException)
            {
                if (InTimeline) historyStatus.Text = ReadingBackup ? "已取消，当前仍显示上次结果。" : "操作已取消，请刷新时间线。";
            }
            catch (Exception ex)
            {
                string reason = ex is InvalidOperationException || ex is IOException ?
                    ex.Message : "操作未完成，请检查文件、文档保护状态和访问权限。";
                if (InTimeline) historyStatus.Text = (ReadingBackup ? "当前仍显示上次结果。" : "") + reason;
                Debug.WriteLine(ex);
            }
            finally
            {
                EndOperation(lease);
                if (!operations.IsClosed)
                {
                    timeline.IsEnabled = true;
                    restoreFooter();
                    if (hadFocus && timeline.IsVisible && IsCurrentWindow && Keyboard.FocusedElement == null)
                    {
                        if (ReadingBackup) timelineBack.Focus();
                        else historyList.Focus();
                    }
                }
            }
        }
    }
}

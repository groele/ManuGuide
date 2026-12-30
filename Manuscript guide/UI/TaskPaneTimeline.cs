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

        private void HistorySelection_Changed(object sender, SelectionChangedEventArgs e)
        {
            var selected = SelectedBackup;
            var targets = new List<object>();
            if (!LookingUp) targets.Add("当前稿件（含未保存编辑）");
            if (selected != null) targets.AddRange(allBackups.Where(x => x != selected));
            compareTarget.ItemsSource = targets;
            compareTarget.SelectedIndex = targets.Count == 0 ? -1 : 0;
            ClearComparison();
        }

        private void CompareTarget_Changed(object sender, SelectionChangedEventArgs e)
        {
            compareBackup.IsEnabled = SelectedBackup != null && compareTarget.SelectedIndex >= 0;
        }

        private void ClearComparison()
        {
            comparison = null;
            restoredFile = null;
            beforeText.Inlines.Clear();
            afterText.Inlines.Clear();
            historyDiff.Visibility = Visibility.Collapsed;
            historyList.Visibility = Visibility.Visible;
            historyTools.Visibility = Visibility.Visible;
            refreshHistory.Content = hasNewBackup ? "有新备份" : "刷新";
            historyTitle.Text = "恢复时间线";
            inspectHistory.Content = LookingUp ? "检查与接续" : "检查备份";
            inspectHistory.Visibility = historyPath == null ? Visibility.Collapsed : Visibility.Visible;
            historyFolder.Content = "打开备份目录";
            compareBackup.Content = "比较差异";
            var selected = SelectedBackup;
            previewBody.Clear();
            historyPreview.Visibility = Visibility.Collapsed;
            previewBackup.Content = "预览正文";
            previewBackup.IsEnabled = restoreBackup.IsEnabled = selected != null;
            compareBackup.IsEnabled = selected != null && compareTarget.SelectedIndex >= 0;
            historyFolder.IsEnabled = !LookingUp || selected != null;
            historyTarget.Visibility = selected == null || compareTarget.Items.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
            historyStatus.Text = selected == null ? "" :
                LookingUp ? "跨盘移动后可点“检查与接续”。恢复时另存为新稿。" : "双击可预览正文，恢复时另存为新稿。";
            UpdateVersionActions();
        }

        private async void PreviewBackup_Click(object sender, RoutedEventArgs e) => await PreviewBackupAsync();

        internal async Task PreviewBackupAsync(bool refresh = false)
        {
            if (!refresh && historyPreview.Visibility == Visibility.Visible) { ClearComparison(); return; }
            var selected = SelectedBackup;
            if (selected == null) return;
            await TimelineWork("正在读取备份正文…", (doc, token) =>
                Task.Run(() => PackageReader.VersionText(selected.Read(token), token), token), ShowPreview);
        }

        internal void ShowPreview(string text)
        {
            ClearComparison();
            inspectHistory.Visibility = versionCommands.Visibility = Visibility.Collapsed;
            historyTools.Visibility = Visibility.Collapsed;
            refreshHistory.Content = "重新读取";
            historyList.Visibility = Visibility.Collapsed;
            historyPreview.Visibility = Visibility.Visible;
            historyTitle.Text = "正文预览";
            previewLabel.Text = SelectedBackup.ToString();
            previewBody.Text = string.IsNullOrWhiteSpace(text) ? "（正文为空）" : text;
            previewBody.ScrollToHome();
            previewBackup.Content = "返回时间线";
            historyStatus.Text = "预览按接受修订后的文字显示。恢复会保留原有格式、批注和修订。";
        }

        private async void CompareBackup_Click(object sender, RoutedEventArgs e) => await CompareBackupAsync();

        internal async Task CompareBackupAsync(bool refresh = false)
        {
            if (!refresh && comparison != null) { ClearComparison(); return; }
            var selected = SelectedBackup;
            if (selected == null || compareTarget.SelectedIndex < 0) return;
            var target = compareTarget.SelectedItem as BackupEntry;
            if (LookingUp && target == null) return;
            await TimelineWork("正在比较正文、格式和图片…", (doc, token) =>
            {
                string snapshot = null;
                if (target == null)
                {
                    var live = new DocumentBackupService.WordSource(doc);
                    if (!live.CanExportDocx) throw new InvalidOperationException("当前文档不支持导出快照，请选择其他备份比较。");
                    snapshot = live.ExportFlatOpc();
                }
                return Task.Run(() => ManuscriptVersionStore.CompareBytes(selected.Read(token),
                    target != null ? target.Read(token) : DocumentBackupService.ComparisonSnapshot(snapshot, token), token), token);
            }, ShowComparison);
        }

        internal void ShowComparison(ManuscriptComparison result)
        {
            ClearComparison();
            inspectHistory.Visibility = versionCommands.Visibility = Visibility.Collapsed;
            historyTools.Visibility = Visibility.Collapsed;
            refreshHistory.Content = "重新比较";
            historyTitle.Text = "比较差异";
            historyList.Visibility = historyTarget.Visibility = Visibility.Collapsed;
            historyDiff.Visibility = Visibility.Visible;
            compareBackup.Content = "返回时间线";
            diffCategory.ItemsSource = new[] { $"正文 ({result.Changes.Count})", $"格式 ({result.Layout.Formats.Count})",
                $"图片 ({result.Layout.Pictures.Count})" };
            diffCategory.SelectedIndex = result.Changes.Count > 0 ? 0 : result.Layout.Formats.Count > 0 ? 1 :
                result.Layout.Pictures.Count > 0 ? 2 : 0;
            comparison = result;
            DiffCategory_Changed(null, null);
        }

        private IReadOnlyList<ComparisonRow> DisplayedChanges => diffCategory.SelectedIndex == 1 ?
            (IReadOnlyList<ComparisonRow>)comparison.Layout.Formats : diffCategory.SelectedIndex == 2 ?
            comparison.Layout.Pictures : comparison.Changes;

        private void DiffCategory_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (comparison == null) return;
            changeIndex = 0;
            var result = comparison;
            int added = result.Changes.Count(row => row.Left == null);
            int removed = result.Changes.Count(row => row.Right == null);
            int edited = result.Changes.Count - added - removed;
            string summary = result.Changes.Count == 0 ? "" : $"改写 {edited} 段 · 新增 {added} 段 · 删除 {removed} 段\n";
            historyStatus.Text = (diffCategory.SelectedIndex == 0 ? summary : diffCategory.SelectedIndex == 1 ?
                "比较已对齐段落的字体、字号和段落属性。\n" : "比较正文嵌入图片的内容与尺寸。\n") +
                (result.Layout.Warning ?? "恢复时使用上方备份。");
            RenderChange();
        }

        private void MoveChange_Click(object sender, RoutedEventArgs e)
        {
            if (comparison == null) return;
            int next = changeIndex + (sender == nextChange ? 1 : -1);
            if (next < 0 || next >= DisplayedChanges.Count) return;
            changeIndex = next;
            RenderChange();
        }

        private void RenderChange()
        {
            var rows = DisplayedChanges;
            int count = rows.Count;
            bool layout = diffCategory.SelectedIndex != 0;
            previousChange.IsEnabled = changeIndex > 0;
            nextChange.IsEnabled = changeIndex + 1 < count;
            changeCount.Text = count > 0 ? $"{changeIndex + 1} / {count} 处" : layout ?
                (comparison.Layout.Warning == null ? "未发现变化" : "部分未比较") : comparison.Complete ? "正文一致" : "未完整比较";
            var row = count > 0 ? rows[changeIndex] : null;
            string Caption(object item) => item is BackupEntry entry ? entry.DisplayName : "当前稿件";
            beforeLabel.ToolTip = SelectedBackup.ToString();
            afterLabel.ToolTip = compareTarget.SelectedItem.ToString();
            beforeLabel.Text = "所选备份 · " + Caption(SelectedBackup) + Paragraph(row?.LeftNumber);
            afterLabel.Text = "比较对象 · " + Caption(compareTarget.SelectedItem) + Paragraph(row?.RightNumber);
            changeScroll.ScrollToTop();
            if (row == null)
            {
                beforeText.Text = layout ? comparison.Layout.Warning ?? "所检查的项目未发现差异。" :
                    comparison.Complete ? "可见正文相同。批注、页眉和页脚未比较。" : comparison.Summary;
                afterText.Text = "";
                return;
            }
            if (layout)
            {
                beforeText.Text = row.Left;
                afterText.Text = row.Right;
                return;
            }
            row.Highlights(out var left, out var right);
            if (row.Left == null && row.Right.Length > 0) right.Add(new ComparisonRow.Span(0, row.Right.Length));
            if (row.Right == null && row.Left.Length > 0) left.Add(new ComparisonRow.Span(0, row.Left.Length));
            RenderSide(beforeText, row.Left, left, true);
            RenderSide(afterText, row.Right, right, false);
        }

        private static string Paragraph(int? number) => number > 0 ? $" · 第 {number} 段" : "";

        private static void RenderSide(TextBlock text, string value, List<ComparisonRow.Span> spans, bool before)
        {
            text.Inlines.Clear();
            if (string.IsNullOrEmpty(value)) { text.Text = value == null ? "（无此段）" : "（空段）"; return; }
            if (spans.Count == 0) { text.Text = value; return; }
            int start = 0;
            foreach (var span in spans)
            {
                if (span.Start > start) text.Inlines.Add(new Run(value.Substring(start, span.Start - start)));
                var run = new Run(value.Substring(span.Start, span.End - span.Start))
                {
                    FontWeight = FontWeights.SemiBold,
                    TextDecorations = before ? TextDecorations.Strikethrough : TextDecorations.Underline
                };
                run.SetResourceReference(TextElement.ForegroundProperty, before ? "PanePriority" : "PaneSuccess");
                text.Inlines.Add(run);
                start = span.End;
            }
            if (start < value.Length) text.Inlines.Add(new Run(value.Substring(start)));
        }

        private async void RestoreBackup_Click(object sender, RoutedEventArgs e)
        {
            var selected = SelectedBackup;
            string original = historyPath;
            if (!IsIdle || selected == null || original == null) return;
            try
            {
                if (!MatchesActiveManuscript()) return;
                var picker = new SaveFileDialog
                {
                    Title = "恢复所选备份为新稿 · " + selected, Filter = "Word 文档 (*.docx)|*.docx",
                    DefaultExt = ".docx", AddExtension = true, CheckPathExists = true, RestoreDirectory = true,
                    FileName = Path.GetFileNameWithoutExtension(historySource.Text) + selected.Created.ToString("_恢复_yyyyMMdd_HHmmss") + ".docx"
                };
                picker.FileOk += (s, args) =>
                {
                    if (!File.Exists(picker.FileName)) return;
                    args.Cancel = true;
                    ShowNotice("此文件已存在，请使用新文件名。", "恢复为副本", MessageBoxButton.OK, MessageBoxImage.Information);
                };
                picker.OverwritePrompt = false;
                if (picker.ShowDialog() != true || original != historyPath || selected != SelectedBackup) return;
                string destination = picker.FileName;
                bool protectedOriginal = false;
                await TimelineWork("正在校验并恢复副本…", async (doc, token) =>
                {
                    if (!LookingUp)
                        protectedOriginal = await CreateOperationPointAsync(doc, BackupOperation.Restore, token);
                    EnsureOperationDocumentIsActive(doc, token);
                    await Task.Run(() => selected.Restore(original, destination, token), token);
                    return destination;
                }, path =>
                {
                    restoredFile = path;
                    historyStatus.Text = "已恢复为 " + Path.GetFileName(path) +
                        (protectedOriginal ? "。已保留恢复前的稿件。" : "。原稿未改动。");
                    historyFolder.Content = "查看恢复的文件";
                });
            }
            catch (Exception ex) { historyStatus.Text = "无法选择恢复位置。" + ex.Message; }
        }

        private void HistoryFolder_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string file = restoredFile ?? SelectedBackup?.FileName;
                if (file == null) { OpenCurrentBackupDirectory(); return; }
                if (restoredFile == null) SelectedBackup.CheckUnchanged();
                PackageReader.ValidateLocal(file);
                Process.Start(new ProcessStartInfo("explorer.exe", "/select,\"" + file + "\"") { UseShellExecute = true });
            }
            catch (Exception) { historyStatus.Text = "无法打开所选文件的位置，请刷新时间线。"; }
        }
    }
}

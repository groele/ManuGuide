using System;
using System.Diagnostics;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Media.Imaging;
using Media = System.Windows.Media;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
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

        private void BackToReview_Click(object sender, RoutedEventArgs e) => ShowReviewPanel();

        private int ScopedIgnoredCount => ActiveScope == null ? ignoredSuggestions.Count : ignoredSuggestions.Count(ActiveScope.Contains);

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

        private string ResolveIgnoreDocPath()
        {
            if (!string.IsNullOrEmpty(activeIgnoreDocPath)) return activeIgnoreDocPath;
            try
            {
                Word.Document doc = GetActiveDocument();
                return doc?.FullName;
            }
            catch { return null; }
        }

        private void ToggleManuscriptIgnored_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            if (panelManuscriptIgnoredDrawer.Visibility == Visibility.Visible)
            {
                panelManuscriptIgnoredDrawer.Visibility = Visibility.Collapsed;
                UpdateReviewControls();
                return;
            }
            string docPath = ResolveIgnoreDocPath();
            if (!ManuscriptIgnoreStore.CanPersistForPath(docPath)) return;
            RenderManuscriptIgnoredDrawer(docPath);
            panelManuscriptIgnoredDrawer.Visibility = Visibility.Visible;
            UpdateReviewControls();
        }

        internal void DisplayManuscriptIgnoresForTest(string docPath, string recoveryDir)
        {
            activeIgnoreDocPath = docPath;
            activeIgnoreRecoveryDir = recoveryDir;
            manuscriptIgnoreEntryCount = ManuscriptIgnoreStore.Load(docPath, recoveryDir).Count;
            RenderManuscriptIgnoredDrawer(docPath);
            panelManuscriptIgnoredDrawer.Visibility = manuscriptIgnoreEntryCount > 0 ? Visibility.Visible : Visibility.Collapsed;
            UpdateReviewControls();
        }

        private void RenderManuscriptIgnoredDrawer(string docPath)
        {
            manuscriptIgnoredRows.Children.Clear();
            var entries = ManuscriptIgnoreStore.Load(docPath, activeIgnoreRecoveryDir);
            manuscriptIgnoreEntryCount = entries.Count;
            foreach (var entry in entries)
            {
                var row = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
                var remove = new Button
                {
                    Content = "移除",
                    Style = (Style)FindResource("GhostButton"),
                    FontSize = 11,
                    Padding = new Thickness(6, 2, 6, 2),
                    Margin = new Thickness(6, 0, 0, 0),
                    ToolTip = "移除此条忽略，保留其他本稿忽略项。"
                };
                remove.SetResourceReference(Control.ForegroundProperty, "PaneAccent");
                string ruleId = entry.RuleId;
                string original = entry.OriginalText;
                remove.Click += (s, e) =>
                {
                    try
                    {
                        ManuscriptIgnoreStore.Remove(docPath, ruleId, original, activeIgnoreRecoveryDir);
                        foreach (var candidate in currentIssues)
                        {
                            if (candidate != null && !candidate.IsFixed && candidate.IsIgnored &&
                                string.Equals(candidate.RuleId ?? string.Empty, ruleId ?? string.Empty, StringComparison.OrdinalIgnoreCase) &&
                                string.Equals(candidate.OriginalText ?? string.Empty, original ?? string.Empty, StringComparison.Ordinal))
                            {
                                candidate.IsIgnored = false;
                            }
                        }
                        RenderManuscriptIgnoredDrawer(docPath);
                        if (manuscriptIgnoreEntryCount == 0)
                            panelManuscriptIgnoredDrawer.Visibility = Visibility.Collapsed;
                        RefreshReview();
                        ShowToast($"已移除忽略项 “{original}”。");
                    }
                    catch (Exception ex)
                    {
                        ShowToast("移除本稿忽略项失败：" + ex.Message);
                    }
                };
                DockPanel.SetDock(remove, Dock.Right);
                row.Children.Add(remove);

                string ruleTitle = DiagnosticRuleRegistry.FindByKey(entry.RuleId)?.Title ?? entry.RuleId;
                var label = new TextBlock
                {
                    Text = $"{ruleTitle} · “{entry.OriginalText}”",
                    FontSize = 11.5,
                    TextTrimming = TextTrimming.CharacterEllipsis,
                    VerticalAlignment = VerticalAlignment.Center,
                    ToolTip = $"{entry.RuleId} · {entry.OriginalText}"
                };
                label.SetResourceReference(TextBlock.ForegroundProperty, "PaneText");
                row.Children.Add(label);
                manuscriptIgnoredRows.Children.Add(row);
            }
        }

        private void ClearManuscriptIgnored_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            try
            {
                string docPath = ResolveIgnoreDocPath();
                if (!ManuscriptIgnoreStore.CanPersistForPath(docPath)) return;
                int cleared = ManuscriptIgnoreStore.Clear(docPath, activeIgnoreRecoveryDir);
                manuscriptIgnoreEntryCount = 0;
                persistentIgnoredCount = 0;
                manuscriptIgnoredRows.Children.Clear();
                panelManuscriptIgnoredDrawer.Visibility = Visibility.Collapsed;
                RefreshReview();
                ShowToast($"已清空 {cleared} 条本稿忽略项，重新扫描后将再次检查。");
            }
            catch (Exception ex)
            {
                ShowToast("清空本稿忽略清单失败：" + ex.Message);
            }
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

        // A frozen image can be safely shared across pane instances and Word windows.
        private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, BitmapImage> HomeIcons =
            new System.Collections.Concurrent.ConcurrentDictionary<string, BitmapImage>(StringComparer.Ordinal);
        private static BitmapImage LoadHomeIcon(string command)
        {
            var bitmap = new BitmapImage();
            using (var image = RibbonIcons.Create(command, 64))
            using (var buffer = new MemoryStream())
            {
                image.Save(buffer, System.Drawing.Imaging.ImageFormat.Png);
                buffer.Position = 0;
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.StreamSource = buffer;
                bitmap.EndInit();
                bitmap.Freeze();
            }
            return bitmap;
        }

        // Reuse the alpha silhouette of the native artwork against dark or high-contrast surfaces.
        private static readonly System.Collections.Concurrent.ConcurrentDictionary<Tuple<string, Media.Color>, Media.ImageSource>
            TintedIcons = new System.Collections.Concurrent.ConcurrentDictionary<Tuple<string, Media.Color>, Media.ImageSource>();
        private readonly List<Image> tileIcons = new List<Image>();

        private Media.ImageSource TileSource(string command)
        {
            var original = HomeIcons.GetOrAdd(command, LoadHomeIcon);
            if (!FluentPalette.Dark && !FluentPalette.HighContrast) return original;
            var tint = (Media.SolidColorBrush)FindResource(FluentPalette.HighContrast ? "PaneText" : "PaneAccent");
            return TintedIcons.GetOrAdd(Tuple.Create(command, tint.Color), key =>
            {
                var drawing = new Media.DrawingGroup { OpacityMask = new Media.ImageBrush(original) };
                using (var context = drawing.Open())
                    context.DrawRectangle(new Media.SolidColorBrush(key.Item2), null, new Rect(0, 0, 32, 32));
                var source = new Media.DrawingImage(drawing);
                source.Freeze();
                return source;
            });
        }

        private void AddHomeTile(StackPanel target, string module, string title, string command, string hint)
        {
            var line = new DockPanel { VerticalAlignment = VerticalAlignment.Center, LastChildFill = true };
            var icon = new Image { Source = TileSource(command), Tag = command, Width = 23, Height = 23,
                Margin = new Thickness(0, 0, 8, 0), Stretch = Media.Stretch.Uniform };
            Media.RenderOptions.SetBitmapScalingMode(icon, Media.BitmapScalingMode.HighQuality);
            tileIcons.Add(icon);
            line.Children.Add(icon);
            var caption = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
            caption.Children.Add(new TextBlock { Text = title, FontSize = 13.5,
                FontWeight = FontWeights.SemiBold, TextTrimming = TextTrimming.CharacterEllipsis });
            var arrow = new TextBlock { FontFamily = new System.Windows.Media.FontFamily("Segoe MDL2 Assets"),
                Text = "\uE76C", FontSize = 11, Margin = new Thickness(5, 0, 2, 0), VerticalAlignment = VerticalAlignment.Center };
            DockPanel.SetDock(arrow, Dock.Right);
            line.Children.Add(arrow);
            var description = new TextBlock { Text = hint, FontSize = 12, LineHeight = 19, TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 5, 0, 0) };
            description.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            caption.Children.Add(description);
            line.Children.Add(caption);
            var button = new Button { Tag = module, ToolTip = hint, Content = line,
                Style = (Style)FindResource("HomeTile") };
            button.Click += StartOverviewScan_Click;
            button.HorizontalContentAlignment = HorizontalAlignment.Stretch;
            System.Windows.Automation.AutomationProperties.SetName(button, title);
            button.Padding = new Thickness(5, 11, 5, 11);
            target.Children.Add(button);
        }

        private void BuildHomePanel()
        {
            txtScanScope.Text = $"全文或所选正文 · {DiagnosticModuleRegistry.FullScanModuleCount} 项检查";
            AddHomeTile(toolList, "language", "文字规范", "btnPunc", "标点、大小写、横线和措辞");
            AddHomeTile(toolList, "science", "科学排版", "btnScience", "数值、单位、上下标和变量斜体");
            AddHomeTile(toolList, "keyword", "检索与定位", "btnKeyword", "统计术语，按词查找和标记");
            AddHomeTile(formatTools, "cleanup", "空格清理", "btnCleanup", "全文核对空格、标点与防断行");
            AddHomeTile(formatTools, "consistency", "图表与交稿", "btnConsistency", "题注顺序、单位/拼写一致与占位符");
            AddHomeTile(scienceList, "data", "数值与单位", "btnData", "单位空格、数字范围、科学计数法");
            AddHomeTile(scienceList, "sub", "上下标", "btnSub", "化学式、变量下标、单位幂次");
            AddHomeTile(scienceList, "ital", "变量斜体", "btnItal", "区分变量、函数和正体短语");
            RefreshScienceOptions();
            AddHomeTile(languageList, "punc", "标点与空格", "btnPunc", "中英文标点、特殊符号和空格");
            AddHomeTile(languageList, "cap", "大小写与缩写", "btnCap", "一致性、缩写首现与交叉引用");
            AddHomeTile(languageList, "dash", "横线混排", "btnDash", "连字符、短横线和混排间距");
            AddHomeTile(languageList, "word", "语病与措辞", "btnWord", "常见英文措辞和冗余表达");
        }

        private void RefreshScienceOptions()
        {
            int total = 0, enabled = 0;
            foreach (var tile in scienceList.Children.OfType<Button>())
            {
                string module = (string)tile.Tag;
                int count = 0;
                foreach (var rule in DiagnosticRuleRegistry.GetRulesForModule(module))
                {
                    total++;
                    if (SettingsManager.IsRuleEnabled(module, rule.RuleId)) count++;
                }
                enabled += count;
                tile.IsEnabled = count > 0;
                ToolTipService.SetShowOnDisabled(tile, true);
                tile.ToolTip = count == 0 ? "请在「管理规则」中启用这一项的检测规则。" :
                    $"检查全文 · 已启用 {count} 条规则";
            }
            btnScienceFull.IsEnabled = btnScienceSelection.IsEnabled = enabled > 0;
            scienceSummary.Text = enabled == 0 ? "三类规则均已关闭。请先在「管理规则」中启用。"
                : $"已启用 {enabled} / {total} 条规则，核对建议后再修改。";
            string script = SettingsManager.Current.UseNativeSubscript ? "Word 原生" : "Unicode";
            string protection = ProtectedRangeService.IsFormulaProtectionEnabled() ? "已开启" : "已关闭";
            scienceOptions.Text = $"角标输出　{script}\n公式保护　{protection}";
        }

        private static bool ScienceRulesDisabled(string scope)
        {
            if (scope != DiagnosticModuleRegistry.Science && !DiagnosticModuleRegistry.IsScienceModule(scope))
                return false;
            return !DiagnosticModuleRegistry.AllModules
                .Where(m => DiagnosticModuleRegistry.Includes(scope, m.ModuleType))
                .SelectMany(m => DiagnosticRuleRegistry.GetRulesForModule(m.ModuleType))
                .Any(rule => SettingsManager.IsRuleEnabled(rule.ModuleType, rule.RuleId));
        }

        private void ScienceScan_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            if (sender == btnScienceSelection) RunUiAsync(() => RunSelectionScanAsync(DiagnosticModuleRegistry.Science));
            else OnScanTriggered(DiagnosticModuleRegistry.Science);
        }

        private void ScienceRules_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            ShowPanel("rules");
            if (ManagingBackups) return;
            ruleSearch.Text = "科学排版";
            ruleGroup.IsExpanded = true;
            ruleSearch.SelectAll();
            ruleSearch.Focus();
            ruleSearch.BringIntoView();
        }

        private void RefreshRepairPage()
        {
            bool ready = displayedReview != null;
            batchPicker.DockActionBar(repairActionHost);
            batchPicker.Display(CanPreviewBatch ? displayedReview : null, ReviewTitle, currentSnapshot);
            repairHeading.Visibility = repairSummary.Visibility = CanPreviewBatch ? Visibility.Collapsed : Visibility.Visible;
            btnInspectReview.Visibility = CanPreviewBatch ? Visibility.Collapsed : Visibility.Visible;
            bool scan = !ready || NeedsBatchRefresh;
            btnInspectReview.SetResourceReference(StyleProperty, scan ? "PrimaryButton" : "SoftButton");
            repairSummary.Text = !ready ? "先检查全文，再选择规则、预览修改。确认前不会修改正文。" :
                NeedsBatchRefresh ? ReviewTitle + " · 请重新检查当前范围。筛选条件将保留，请重新确认勾选和忽略项。" :
                !string.IsNullOrEmpty(txtReviewSummary.Text) ? txtReviewSummary.Text :
                $"共 {displayedReview.Visible.Count} 条建议，{displayedReview.ManualCount} 条需人工确认。";
            btnInspectReview.Content = !ready ? "开始全文检测" : NeedsBatchRefresh ? "重新检查并预览" : "继续核对建议";
            repairFilters.Visibility = ready ? Visibility.Visible : Visibility.Collapsed;
            btnShowFixable.IsEnabled = ready;
            btnRestoreReview.IsEnabled = ready && btnRestoreIgnored.Visibility == Visibility.Visible;
            btnRestoreReview.Visibility = btnRestoreReview.IsEnabled ? Visibility.Visible : Visibility.Collapsed;
        }

        private void ClearOwnedMarks_Click(object sender, RoutedEventArgs e)
        {
            if (IsIdle) OnClearHighlightsRequested("all");
        }

        private void RepairPage_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            if (sender == btnRestoreReview) { OnReviewRequested(ReviewCommand.RestoreIgnored); return; }
            if (sender == btnInspectReview && (displayedReview == null || NeedsBatchRefresh))
            {
                RunUiAsync(PrepareBatchAsync);
                return;
            }
            if (displayedReview == null) return;
            ShowReviewPanel();
            if (sender == btnShowFixable) cmbIssueState.SelectedIndex = (int)ReviewFilter.Automatic;
        }

        private void StartOverviewScan_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            string module = (sender as Button)?.Tag as string;
            if (module == "all") OnFullScanRequested();
            else if (module == "keyword") OnScanTriggered(module);
            else if (module == "language" || module == "science" || module == "repairs" || module == "format")
                ShowPanel(module);
            else if (module == "backup") OnReviewRequested(ReviewCommand.Backup);
            else if (DiagnosticModuleRegistry.Find(module) != null) OnScanTriggered(module);
        }
    }
}

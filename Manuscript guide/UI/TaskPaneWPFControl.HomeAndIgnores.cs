using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Imaging;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Media = System.Windows.Media;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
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

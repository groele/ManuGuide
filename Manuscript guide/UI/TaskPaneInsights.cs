using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;
using CountPart = Manuscript_guide.Services.ManuscriptInsights.Part;
using Tally = Manuscript_guide.Services.ManuscriptInsights.Tally;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private string statisticsDocument, figuresDocument;
        private const int InsightsPageSize = 10;
        private sealed class InsightView
        {
            internal ManuscriptInsights Report;
            internal string Snapshot, Caption;
            internal bool Selection, AuthorYear;
            internal int Page;
        }
        private InsightView statisticsView, figuresView;
        private ManuscriptInsights.FigureSlot selectedFigureSlot;
        private readonly List<(Button Chip, ManuscriptInsights.FigureSlot Slot)> figureBoardChips =
            new List<(Button, ManuscriptInsights.FigureSlot)>();
        private bool changingFigureFilter;

        private async Task OpenInsightsAsync(ReviewCommand command)
        {
            bool figures = command == ReviewCommand.RefreshFigures || command == ReviewCommand.CaptionIndex ||
                command == ReviewCommand.CrossLinks || command == ReviewCommand.Literature;
            Visibility = Visibility.Visible;
            ShowPanel(figures ? "figures" : "statistics");
            if (figures)
            {
                changingFigureFilter = true;
                try
                {
                    figureFilter.SelectedIndex = command == ReviewCommand.CaptionIndex ? 1 :
                        command == ReviewCommand.Literature ? 2 : command == ReviewCommand.CrossLinks ? 3 : 0;
                }
                finally { changingFigureFilter = false; }
                if (command != ReviewCommand.RefreshFigures && ReuseFigures()) return;
            }
            if (command == ReviewCommand.LengthGoal) lengthOptions.IsExpanded = true;
            if (command == ReviewCommand.ChapterStats) lengthOptions.IsExpanded = false;
            if (!await RunInsightsAsync(figures, command == ReviewCommand.SelectionStats) || !IsCurrentWindow) return;
            if (!panelStatistics.IsVisible) return;
            if (command == ReviewCommand.LengthGoal)
            {
                lengthLimit.Focus();
                lengthLimit.SelectAll();
            }
            else if (command == ReviewCommand.ChapterStats)
                await Dispatcher.InvokeAsync(() =>
                {
                    if (panelStatistics.IsVisible && IsCurrentWindow) chapterHeader.BringIntoView();
                }, System.Windows.Threading.DispatcherPriority.Loaded);
        }

        private void LengthLimit_Changed(object sender, TextChangedEventArgs args) => UpdateLengthGoal();
        private void LengthUnit_Changed(object sender, SelectionChangedEventArgs args) => UpdateLengthGoal();

        private static string DescribeCount(Tally count) => count.Han == 0 ? $"{count.Words:N0} 词" :
            count.Words == 0 ? $"{count.Han:N0} 字" : $"{count.Words:N0} 英文词　{count.Han:N0} 汉字";

        private Tally BodyCount(ManuscriptInsights data) => data.Total(CountPart.Main) +
            (includeMethods.IsChecked == true ? data.Total(CountPart.Methods) : default);

        private void CountMethods_Click(object sender, RoutedEventArgs e)
        {
            if (statisticsView == null || statisticsView.Selection) return;
            PresentBody(statisticsView.Report);
            UpdateLengthGoal();
            RenderInsights(false);
        }

        private void PresentBody(ManuscriptInsights data)
        {
            var body = BodyCount(data);
            var methods = data.Total(CountPart.Methods);
            var summary = data.Total(CountPart.Abstract);
            bodyTotal.Text = !data.HasBody ? "未识别到正文" : body.Empty ? "所选范围无正文" : DescribeCount(body);
            string PartText(Tally part) => part.Empty ? "未识别" : DescribeCount(part);
            bodyParts.Text = $"摘要 {PartText(summary)}　方法 {PartText(methods)}";
            var warnings = new List<string>();
            if (!data.HasBody) warnings.Add("可选中正文点击“统计选区”。");
            else
            {
                if (!data.HasIntroduction) warnings.Add("未识别引言，仅汇总已识别的正文章节。");
                if (!data.HasEnd) warnings.Add("未识别文后边界，请核对末章。");
                if (data.Ambiguous) warnings.Add("章节顺序不明确，请核对范围。");
            }
            if (data.TableUncertain) warnings.Add("表格范围需人工复核。");
            bodyNote.Text = warnings.Count == 0 ? "不含摘要、图表、参考文献和文后声明。" : string.Join("", warnings);
        }

        private void UpdateLengthGoal()
        {
            if (lengthStatus == null || lengthProgress == null) return;
            lengthProgress.Visibility = Visibility.Collapsed;
            if (statisticsView == null) { lengthStatus.Text = "请先统计范围内的文字。"; return; }
            if (!int.TryParse(lengthLimit.Text.Trim(), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out int limit) || limit <= 0)
            {
                lengthStatus.Text = "输入正整数查看剩余篇幅。";
                return;
            }
            bool han = lengthUnit.SelectedIndex == 1;
            var data = statisticsView.Report;
            string scope = statisticsView.Selection ? "选区" : "全文";
            var value = new Tally { Words = data.Words, Han = data.Han };
            if (!statisticsView.Selection && lengthScope.SelectedIndex != 2)
            {
                bool summary = lengthScope.SelectedIndex == 1;
                scope = summary ? "摘要" : includeMethods.IsChecked == true ? "正文（含方法）" : "正文（不含方法）";
                value = summary ? data.Total(CountPart.Abstract) : BodyCount(data);
                if (value.Empty)
                {
                    lengthStatus.Text = $"未识别到{scope}，可切换到全文或统计选区。";
                    return;
                }
            }
            int count = han ? value.Han : value.Words;
            string unit = han ? "汉字" : "英文词";
            string remainder = count > limit ? $"超出 {count - limit:N0}" : $"剩余 {limit - count:N0}";
            double percent = 100.0 * count / limit;
            lengthStatus.Text = $"{scope} {count:N0} / {limit:N0} {unit}　{remainder}";
            lengthProgress.Value = Math.Min(100, percent);
            lengthProgress.Visibility = Visibility.Visible;
        }

        private void ChapterUnit_Changed(object sender, SelectionChangedEventArgs args)
        {
            if (statisticsView != null) RenderInsights(false);
        }

        private void ClearInsights(bool figures, string message = "稿件已切换，请重新读取。")
        {
            if (figures)
            {
                figuresView = null;
                figuresDocument = null;
                selectedFigureSlot = null;
                figureBoardChips.Clear();
                figuresBoardRows.Children.Clear();
                figuresSlotPanels.Children.Clear();
                figuresSlotDetail.Visibility = Visibility.Collapsed;
            }
            else { statisticsView = null; statisticsDocument = null; UpdateLengthGoal(); }
            (figures ? figuresRows : statisticsRows).Children.Clear();
            (figures ? figuresResult : statisticsResult).Visibility = Visibility.Collapsed;
            (figures ? figuresStatus : statisticsStatus).Text = message;
        }

        private async void Insights_Click(object sender, RoutedEventArgs args)
        {
            var tag = (string)((Button)sender).Tag;
            await RunInsightsAsync(tag == "figures", tag == "selection");
        }

        private static string ReadInsightText(Word.Range range)
        {
            var mode = range.TextRetrievalMode;
            mode.IncludeFieldCodes = false;
            mode.IncludeHiddenText = false;
            string text = range.Text;
            if (text == null || text.IndexOfAny(new[] { '\u0013', '\u0014', '\u0015' }) >= 0)
                throw new InvalidOperationException("未能读取可见文字，请在 Word 显示域结果后重试。");
            return text;
        }

        // Only aggregate reads on the Office dispatcher. Table counts refer to
        // real Word tables and are deliberately separate from numbered captions.
        private static string WordCounts(Word.Range range)
        {
            string Count(Func<int> read)
            {
                try { int n = read(); return n >= 0 ? n.ToString("N0") : "—"; }
                catch (COMException) { return "—"; }
            }
            string result = $"Word 字数 {Count(() => range.ComputeStatistics(Word.WdStatistic.wdStatisticWords))}" +
                $"　段落 {Count(() => range.Paragraphs.Count)}\n表格 {Count(() => range.Tables.Count)}" +
                $"　行内对象 {Count(() => range.InlineShapes.Count)}";
            return result + $"\n批注 {Count(() => range.Comments.Count)}　修订 {Count(() => range.Revisions.Count)}";
        }

        private static List<string> ReadTableBlocks(Word.Range range, System.Threading.CancellationToken token)
        {
            var blocks = new List<string>();
            try
            {
                var tables = range.Tables;
                int count = Math.Min(256, tables.Count);
                for (int i = 1; i <= count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    blocks.Add(ReadInsightText(tables[i].Range));
                }
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException)
            {
                // Unmatched cell markers are reported as uncertain by CountSections.
                System.Diagnostics.Debug.WriteLine(ex);
            }
            return blocks;
        }

        internal async Task<bool> RunInsightsAsync(bool figures, bool selection)
        {
            if (!IsIdle || !IsCurrentWindow || (figures && selection)) return false;
            var restore = CaptureReviewFooter();
            OperationCoordinator.Lease lease = null;
            ClearInsights(figures, "正在读取稿件…");
            try
            {
                var doc = host == null && Globals.ThisAddIn == null ? null : GetActiveDocument();
                if (doc == null) { ClearInsights(figures, "请先在 Word 中打开稿件。"); return false; }
                lease = await BeginOperationAsync(doc, OperationKind.Insights);
                var token = lease.Token;
                txtFooterStatus.Text = figures ? "正在核对图表和引用…" : "正在统计篇幅…";
                progressAudit.IsIndeterminate = true;
                var range = selection ? WordHost.Selection.Range.Duplicate : doc.Content;
                if (range.StoryType != Word.WdStoryType.wdMainTextStory || range.Start == range.End)
                    throw new InvalidOperationException("请先在主文档正文中选中文字。");
                int start = range.Start, end = range.End;
                var text = ReadInsightText(range);
                if (text.Length > ManuscriptInsights.TextLimit)
                    throw new InvalidOperationException("超过 200 万字符，请缩小统计范围或分稿核对。");
                bool authorYear = figures && citationFormat.SelectedIndex == 1;
                string counts = figures ? null : WordCounts(range);
                var tables = !figures && !selection && text.IndexOf('\a') >= 0 ? ReadTableBlocks(range, token) : null;
                var report = await Task.Run(() => ManuscriptInsights.Read(text, figures, authorYear, token, tables), token);
                EnsureOperationDocumentIsActive(doc, token);
                if (!IsCurrentWindow) throw new OperationCanceledException();
                var live = selection ? WordHost.Selection.Range.Duplicate : doc.Content;
                if (live.StoryType != Word.WdStoryType.wdMainTextStory || live.Start != start || live.End != end ||
                    !string.Equals(text, ReadInsightText(live), StringComparison.Ordinal))
                    throw new InvalidOperationException("读取期间稿件或选区已变化，请重新运行。");
                EnsureOperationDocumentIsActive(doc, token);
                var view = new InsightView
                {
                    Snapshot = selection ? null : text, Report = report, Selection = selection, AuthorYear = authorYear,
                    Caption = (figures ? (authorYear ? "全文 · 作者年份制" : "全文 · 编号制") :
                        selection ? "正文选区" : "全文") + "　" + DateTime.Now.ToString("HH:mm:ss")
                };
                if (figures) { figuresDocument = lease.DocumentId; figuresView = view; }
                else { statisticsDocument = lease.DocumentId; statisticsView = view; }
                PresentInsights(figures, view, counts);
                return true;
            }
            catch (OperationCanceledException)
            {
                ClearInsights(figures, "已停止读取，请重新运行。");
            }
            catch (Exception ex)
            {
                ClearInsights(figures, ex is InvalidOperationException ? ex.Message :
                    "未能完成读取。请检查活动稿件和选区后重试。");
                System.Diagnostics.Debug.WriteLine(ex);
            }
            finally
            {
                EndOperation(lease);
                restore();
            }
            return false;
        }

        private static List<SubmissionCheck> AttentionRows(ManuscriptInsights report) =>
            report.Problems.Concat(report.Citations.Where(c => c.Level != SubmissionLevel.Info)).ToList();

        private void PresentInsights(bool figures, InsightView view, string counts)
        {
            var data = view.Report;
            (figures ? figuresStatus : statisticsStatus).Text = view.Caption +
                (data.Truncated ? "　每类明细最多显示 500 项" : "　编辑后请刷新");
            if (figures)
            {
                figuresTotal.Text = $"图题 {data.Figures:N0}　表题 {data.Tables:N0}";
                figuresDetail.Text = $"正文提及　图 {data.CitedFigures:N0}　表 {data.CitedTables:N0}　·　待核对 {AttentionRows(data).Count:N0} 项";
                figuresKpiComplete.Text = data.BoardCompleteCount.ToString("N0");
                figuresKpiWarning.Text = data.BoardWarningCount.ToString("N0");
                figuresKpiMissing.Text = data.BoardMissingCount.ToString("N0");
                figuresKpiComplete.SetResourceReference(TextBlock.ForegroundProperty, data.BoardCompleteCount > 0 ? "PaneSuccess" : "PaneSecondary");
                figuresKpiWarning.SetResourceReference(TextBlock.ForegroundProperty, data.BoardWarningCount > 0 ? "PaneWarning" : "PaneSecondary");
                figuresKpiMissing.SetResourceReference(TextBlock.ForegroundProperty, data.BoardMissingCount > 0 ? "PanePriority" : "PaneSecondary");
                RenderFigureBoard(data);
            }
            else
            {
                if (data.Words == 0 && data.Han > 0) chapterUnit.SelectedIndex = 1;
                else if (data.Han == 0 && data.Words > 0) chapterUnit.SelectedIndex = 0;
                lengthScope.Visibility = bodySummary.Visibility = view.Selection ? Visibility.Collapsed : Visibility.Visible;
                if (!view.Selection) PresentBody(data);
                UpdateLengthGoal();
                statisticsTotal.Text = (view.Selection ? "选区" : "全文") + $"　英文词 {data.Words:N0}　汉字 {data.Han:N0}";
                statisticsDetail.Text = $"非空白字符 {data.Characters:N0}\n{counts}\n" +
                    $"图题 {data.Figures:N0}　表题 {data.Tables:N0}";
                if (!view.Selection)
                    statisticsDetail.Text += $"\n图表注 {DescribeCount(data.Total(CountPart.Legends))}" +
                        $"　表格 {DescribeCount(data.Total(CountPart.TableText))}\n参考文献 {DescribeCount(data.Total(CountPart.References))}";
            }
            (figures ? figuresResult : statisticsResult).Visibility = Visibility.Visible;
            RenderInsights(figures);
        }

        private void RenderInsights(bool figures)
        {
            var view = figures ? figuresView : statisticsView;
            if (view == null) return;
            var panel = figures ? figuresRows : statisticsRows;
            panel.Children.Clear();
            var data = view.Report;
            var rows = !figures ? data.Sections : figureFilter.SelectedIndex == 1 ? data.Inventory :
                figureFilter.SelectedIndex == 2 ? data.Citations :
                figureFilter.SelectedIndex == 3 ? data.Links : AttentionRows(data);
            int last = Math.Max(0, (rows.Count - 1) / InsightsPageSize);
            int page = view.Page = Math.Max(0, Math.Min(last, view.Page));
            (figures ? figuresPages : statisticsPages).Visibility = last == 0 ? Visibility.Collapsed : Visibility.Visible;
            (figures ? figuresPrev : statisticsPrev).IsEnabled = page != 0;
            (figures ? figuresNext : statisticsNext).IsEnabled = page < last;
            (figures ? figuresPage : statisticsPage).Text = $"{page + 1} / {last + 1}";
            (figures ? figuresScroller : statisticsScroller).ScrollToTop();
            TextBlock Label(string text, bool title)
            {
                var label = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap,
                    FontWeight = title ? FontWeights.SemiBold : FontWeights.Normal, LineHeight = 19,
                    Margin = new Thickness(0, title ? 10 : 3, 0, 0) };
                label.SetResourceReference(TextBlock.ForegroundProperty, title ? "PaneText" : "PaneSecondary");
                return label;
            }
            if (rows.Count == 0)
                panel.Children.Add(Label(!figures ? "未识别到常见独立章节标题。总量仍按所选范围统计。" :
                    figureFilter.SelectedIndex == 1 ? "未识别到编号题注。" :
                    figureFilter.SelectedIndex == 3 ? "未识别到正文图表引用或常见交叉引用报错。" :
                    "本次范围内未发现待核对项。", false));
            if (figures && figureFilter.SelectedIndex == 3 && rows.Count != 0)
                panel.Children.Add(Label("每个编号列出首处正文提及。点“原文”或“题注”在两处间定位。", false));
            foreach (var row in rows.Skip(page * InsightsPageSize).Take(InsightsPageSize))
            {
                var head = new DockPanel();
                if (!view.Selection && !string.IsNullOrWhiteSpace(row.Target) && row.Target.Length <= 100)
                {
                    bool linked = data.LinkedCaption.TryGetValue(row, out string caption);
                    if (linked)
                    {
                        var go = new Button { Content = "题注", Padding = new Thickness(4, 3, 4, 3),
                            Style = (Style)FindResource("GhostButton"), Margin = new Thickness(3, 5, 0, 0) };
                        go.SetResourceReference(Control.ForegroundProperty, "PaneAccent");
                        AutomationProperties.SetName(go, "定位题注 " + row.Title);
                        go.Click += (s, e) =>
                        {
                            if (!TryLocateInsight(true, caption)) ShowToast("题注已变化或无法唯一定位，请重新核对。");
                        };
                        DockPanel.SetDock(go, Dock.Right);
                        head.Children.Add(go);
                    }
                    var jump = new Button { Content = linked ? "原文" : "定位", Padding = new Thickness(7, 3, 7, 3),
                        Style = (Style)FindResource("GhostButton"), Margin = new Thickness(5, 5, 0, 0) };
                    jump.SetResourceReference(Control.ForegroundProperty, "PaneAccent");
                    AutomationProperties.SetName(jump, "定位 " + row.Title);
                    jump.Click += (s, e) =>
                    {
                        if (!TryLocateInsight(figures, row.Target))
                            ShowToast("文字已变化或无法唯一定位，请刷新后核对。");
                    };
                    DockPanel.SetDock(jump, Dock.Right);
                    head.Children.Add(jump);
                }
                head.Children.Add(Label((row.Level == SubmissionLevel.Info || row.Level == SubmissionLevel.Review ? "" : row.Label + " · ") + row.Title, true));
                panel.Children.Add(head);
                if (!figures && data.ChapterCounts.TryGetValue(row, out var chapter))
                {
                    bool han = chapterUnit.SelectedIndex == 1;
                    int total = han ? data.Han : data.Words;
                    int part = han ? chapter.Han : chapter.Words;
                    double ratio = total > 0 ? (double)part / total : 0;
                    var kind = data.ChapterParts[row];
                    bool included = kind == CountPart.Main || (kind == CountPart.Methods && includeMethods.IsChecked == true);
                    string suffix = !view.Selection && included ? "　计入正文" : "";
                    panel.Children.Add(Label(row.Detail + (total == 0 ? "" : $"　占{(view.Selection ? "选区" : "全文")} {ratio:P1}") + suffix, false));
                    var bar = new ProgressBar { Height = 4, Maximum = 1, Value = ratio, Margin = new Thickness(0, 5, 0, 4) };
                    AutomationProperties.SetName(bar, row.Title + (han ? "汉字" : "英文词") + "占总量比例");
                    bar.SetResourceReference(Control.ForegroundProperty, "PaneAccent");
                    bar.SetResourceReference(Control.BackgroundProperty, "PaneHover");
                    panel.Children.Add(bar);
                }
                else panel.Children.Add(Label(row.Detail, false));
            }
        }

        internal bool TryLocateInsight(bool figures, string target)
        {
            var view = figures ? figuresView : statisticsView;
            string id = figures ? figuresDocument : statisticsDocument;
            return view?.Snapshot != null && !string.IsNullOrEmpty(id) &&
                TryLocateVisibleText(target, doc => IsCurrentWindow && id == GetDocumentIdentitySafe(doc) &&
                    ReferenceEquals(view, figures ? figuresView : statisticsView), view.Snapshot);
        }

        private bool ReuseFigures()
        {
            var view = figuresView;
            if (view == null || view.AuthorYear != (citationFormat.SelectedIndex == 1) || !IsCurrentWindow) return false;
            try
            {
                var doc = GetActiveDocument();
                if (doc == null || figuresDocument != GetDocumentIdentitySafe(doc) ||
                    !string.Equals(view.Snapshot, ReadInsightText(doc.Content), StringComparison.Ordinal)) return false;
                view.Page = 0;
                RenderInsights(true);
                return true;
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException) { return false; }
        }

        private async void CitationFormat_Changed(object sender, SelectionChangedEventArgs args)
        {
            if (figuresView != null && IsIdle) await RunInsightsAsync(true, false);
        }

        private async void FigureFilter_Changed(object sender, SelectionChangedEventArgs args)
        {
            if (!changingFigureFilter && figuresView != null && IsIdle && !ReuseFigures())
                await RunInsightsAsync(true, false);
        }

        private void InsightsPage_Click(object sender, RoutedEventArgs args)
        {
            bool figures = (string)((Button)sender).Tag == "figures";
            var view = figures ? figuresView : statisticsView;
            if (view == null) return;
            view.Page += sender == figuresNext || sender == statisticsNext ? 1 : -1;
            RenderInsights(figures);
        }

        private void InsightsCopy_Click(object sender, RoutedEventArgs args)
        {
            bool figures = (string)((Button)sender).Tag == "figures";
            var view = figures ? figuresView : statisticsView;
            if (view == null || !IsIdle || !IsCurrentWindow) return;
            var report = view.Report;
            var details = figures ? AttentionRows(report) : report.Sections;
            string text = view.Caption + "\n" + (figures ? figuresTotal.Text + "\n" + figuresDetail.Text :
                statisticsTotal.Text + "\n" + statisticsDetail.Text);
            if (figures)
            {
                var boardLines = report.FigureBoards.Select(b =>
                {
                    string nums = string.Join(" ", b.Slots.Select(s => s.DisplayLabel + (string.IsNullOrEmpty(s.BadgeText) ? "" : "[" + s.BadgeText + "]")));
                    return $"{b.SeriesName}（题注 {b.CaptionCount} / 引用 {b.CitedCount}）：{nums}";
                });
                if (boardLines.Any()) text += "\n" + string.Join("\n", boardLines);
            }
            if (!figures && !view.Selection)
                text += "\n正文估算（" + (includeMethods.IsChecked == true ? "含方法" : "不含方法") + "）" +
                    bodyTotal.Text + "\n" + bodyParts.Text + "\n" + bodyNote.Text;
            if (!figures && lengthOptions.IsExpanded && lengthProgress.Visibility == Visibility.Visible) text += "\n" + lengthStatus.Text;
            if (report.Truncated) text += "\n明细已截断，每类最多列出 500 项。";
            try
            {
                Clipboard.SetText(text + "\n" + string.Join("\n", details.Select(r =>
                    figures ? r.Label + " · " + r.Title : r.Title + "　" + r.Detail)));
                ShowToast("已复制本次摘要。");
            }
            catch (ExternalException) { ShowToast("剪贴板正忙，请稍后再试。"); }
        }

        internal void DisplayFiguresForTest(ManuscriptInsights report)
        {
            var view = new InsightView { Snapshot = null, Report = report, Caption = "测试视图" };
            figuresView = view;
            PresentInsights(true, view, null);
        }

        private void RenderFigureBoard(ManuscriptInsights data)
        {
            figuresBoardRows.Children.Clear();
            figureBoardChips.Clear();
            selectedFigureSlot = null;

            if (data.FigureBoards.Count == 0)
            {
                figuresBoardExpander.Visibility = Visibility.Collapsed;
                figuresSlotDetail.Visibility = Visibility.Collapsed;
                return;
            }

            figuresBoardExpander.Visibility = Visibility.Visible;
            int alerts = data.BoardMissingCount + data.SubfigureIssueCount;
            figuresBoardExpander.Header = $"编号与子图看板 · {data.FigureBoards.Count} 系列" +
                (alerts > 0 ? $" · {alerts} 处异常" : "");

            // Auto-select the highest-severity slot so reviewers see key issues immediately.
            foreach (var b in data.FigureBoards)
            {
                var firstMissing = b.Slots.FirstOrDefault(s => s.Status == ManuscriptInsights.FigureSlotStatus.Missing);
                if (firstMissing != null) { selectedFigureSlot = firstMissing; break; }
            }
            if (selectedFigureSlot == null)
            {
                foreach (var b in data.FigureBoards)
                {
                    var firstWarn = b.Slots.FirstOrDefault(s => s.Status == ManuscriptInsights.FigureSlotStatus.Warning);
                    if (firstWarn != null) { selectedFigureSlot = firstWarn; break; }
                }
            }

            const int maxChipsPerSeries = 48;
            foreach (var board in data.FigureBoards)
            {
                var card = new Border
                {
                    CornerRadius = new CornerRadius(5),
                    BorderThickness = new Thickness(1),
                    Padding = new Thickness(9, 7, 9, 5),
                    Margin = new Thickness(0, 0, 0, 6)
                };
                card.SetResourceReference(Border.BackgroundProperty, "PaneSurface");
                card.SetResourceReference(Border.BorderBrushProperty, "PaneLine");

                var stack = new StackPanel();
                var header = new DockPanel { Margin = new Thickness(0, 0, 0, 5) };
                var meta = new TextBlock { FontSize = 11, VerticalAlignment = VerticalAlignment.Center };
                if (board.GapCount > 0)
                {
                    meta.Text = $"题注 {board.CaptionCount} · 引用 {board.CitedCount} · 缺/重 {board.GapCount}";
                    meta.SetResourceReference(TextBlock.ForegroundProperty, "PanePriority");
                }
                else if (board.SubfigureIssueCount > 0)
                {
                    meta.Text = $"题注 {board.CaptionCount} · 引用 {board.CitedCount} · 子图异常 {board.SubfigureIssueCount}";
                    meta.SetResourceReference(TextBlock.ForegroundProperty, "PaneWarning");
                }
                else
                {
                    meta.Text = $"题注 {board.CaptionCount} · 引用 {board.CitedCount}";
                    meta.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                }
                DockPanel.SetDock(meta, Dock.Right);
                header.Children.Add(meta);
                var title = new TextBlock
                {
                    Text = board.SeriesName,
                    FontSize = 12.5,
                    FontWeight = FontWeights.SemiBold,
                    VerticalAlignment = VerticalAlignment.Center
                };
                title.SetResourceReference(TextBlock.ForegroundProperty, "PaneText");
                header.Children.Add(title);
                stack.Children.Add(header);

                var wrap = new WrapPanel();
                int shown = Math.Min(board.Slots.Count, maxChipsPerSeries);
                for (int i = 0; i < shown; i++)
                {
                    var slot = board.Slots[i];
                    string text = string.IsNullOrEmpty(slot.BadgeText)
                        ? slot.DisplayLabel
                        : slot.DisplayLabel + " " + slot.BadgeText;
                    if (string.IsNullOrEmpty(slot.BadgeText) && slot.Subfigures != null && slot.Subfigures.Entries.Count > 0)
                    {
                        text += $" ({slot.Subfigures.Entries.First().Label}–{slot.Subfigures.Entries.Last().Label})";
                    }

                    var chip = new Button
                    {
                        Content = text,
                        FontSize = 11.5,
                        MinWidth = 34,
                        Padding = new Thickness(7, 3, 7, 3),
                        Margin = new Thickness(0, 0, 5, 5),
                        ToolTip = slot.FullLabel + "：" + slot.SummaryLine
                    };
                    AutomationProperties.SetName(chip, slot.FullLabel + " " + slot.SummaryLine);
                    var capturedSlot = slot;
                    chip.Click += (s, e) =>
                    {
                        selectedFigureSlot = capturedSlot;
                        UpdateFigureBoardChipStyles();
                        RenderSelectedFigureSlot(capturedSlot);
                    };
                    wrap.Children.Add(chip);
                    figureBoardChips.Add((chip, slot));
                }
                if (board.Slots.Count > maxChipsPerSeries)
                {
                    var more = new TextBlock
                    {
                        Text = $"+{board.Slots.Count - maxChipsPerSeries} 项",
                        FontSize = 11,
                        VerticalAlignment = VerticalAlignment.Center,
                        Margin = new Thickness(2, 0, 0, 5)
                    };
                    more.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                    wrap.Children.Add(more);
                }

                stack.Children.Add(wrap);
                card.Child = stack;
                figuresBoardRows.Children.Add(card);
            }

            UpdateFigureBoardChipStyles();
            RenderSelectedFigureSlot(selectedFigureSlot);
        }

        private void UpdateFigureBoardChipStyles()
        {
            foreach (var (chip, slot) in figureBoardChips)
            {
                bool selected = ReferenceEquals(slot, selectedFigureSlot);
                string fgKey = slot.Status == ManuscriptInsights.FigureSlotStatus.Missing
                    ? "PanePriority"
                    : slot.Status == ManuscriptInsights.FigureSlotStatus.Warning
                        ? "PaneWarning"
                        : "PaneSuccess";
                chip.SetResourceReference(Control.ForegroundProperty, fgKey);
                chip.SetResourceReference(Control.BackgroundProperty, selected ? "PaneSelection" : "PaneQuiet");
                chip.SetResourceReference(Control.BorderBrushProperty, selected ? "PaneAccent" : fgKey);
                chip.BorderThickness = new Thickness(selected ? 1.6 : 1);
                chip.FontWeight = selected ? FontWeights.SemiBold : FontWeights.Normal;
            }
        }

        private void RenderSelectedFigureSlot(ManuscriptInsights.FigureSlot slot)
        {
            if (slot == null)
            {
                figuresSlotDetail.Visibility = Visibility.Collapsed;
                return;
            }

            figuresSlotDetail.Visibility = Visibility.Visible;
            string statusTag = string.IsNullOrEmpty(slot.BadgeText) ? "完整" : slot.BadgeText;
            figuresSlotTitle.Text = $"{slot.FullLabel} · {statusTag}";
            string titleColor = slot.Status == ManuscriptInsights.FigureSlotStatus.Missing
                ? "PanePriority"
                : slot.Status == ManuscriptInsights.FigureSlotStatus.Warning
                    ? "PaneWarning"
                    : "PaneSuccess";
            figuresSlotTitle.SetResourceReference(TextBlock.ForegroundProperty, titleColor);
            figuresSlotSummary.Text = slot.SummaryLine;

            figuresSlotPanels.Children.Clear();
            if (slot.Subfigures != null && slot.Subfigures.Entries.Count > 0)
            {
                figuresSlotPanelsHost.Visibility = Visibility.Visible;
                foreach (var entry in slot.Subfigures.Entries)
                {
                    string mark = entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Complete
                        ? ""
                        : entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Uncited
                            ? " 未引"
                            : " 缺";
                    string colorKey = entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Complete
                        ? "PaneSuccess"
                        : entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Uncited
                            ? "PaneWarning"
                            : "PanePriority";

                    bool canJump = slot.SubfigureTargets.TryGetValue(entry.Label, out string panelTarget) &&
                        !string.IsNullOrEmpty(panelTarget);
                    var pChip = new Button
                    {
                        Content = $"({entry.Label}){mark}",
                        FontSize = 11.5,
                        Padding = new Thickness(7, 2, 7, 2),
                        Margin = new Thickness(0, 0, 5, 4),
                        IsEnabled = canJump,
                        ToolTip = entry.Reason + (canJump ? " 点击定位正文引用。" : string.Empty)
                    };
                    pChip.SetResourceReference(Control.ForegroundProperty, colorKey);
                    pChip.SetResourceReference(Control.BorderBrushProperty, colorKey);
                    if (canJump)
                    {
                        string target = panelTarget;
                        pChip.Click += (s, e) =>
                        {
                            if (!TryLocateInsight(true, target))
                                ShowToast("子图引用位置已变化或无法唯一定位，请重新核对。");
                        };
                    }
                    figuresSlotPanels.Children.Add(pChip);
                }
            }
            else
            {
                figuresSlotPanelsHost.Visibility = Visibility.Collapsed;
            }

            bool hasCite = !string.IsNullOrEmpty(slot.CitationTarget);
            bool hasCap = !string.IsNullOrEmpty(slot.CaptionTarget);
            btnSlotJumpCite.Visibility = hasCite ? Visibility.Visible : Visibility.Collapsed;
            btnSlotJumpCite.IsEnabled = hasCite;
            btnSlotJumpCaption.Visibility = hasCap ? Visibility.Visible : Visibility.Collapsed;
            btnSlotJumpCaption.IsEnabled = hasCap;
            figuresSlotActions.Visibility = (hasCite || hasCap) ? Visibility.Visible : Visibility.Collapsed;
        }

        private void CloseFigureSlotDetail_Click(object sender, RoutedEventArgs e)
        {
            selectedFigureSlot = null;
            UpdateFigureBoardChipStyles();
            figuresSlotDetail.Visibility = Visibility.Collapsed;
        }

        private void FigureSlotJump_Click(object sender, RoutedEventArgs e)
        {
            if (selectedFigureSlot == null) return;
            string which = (sender as Button)?.Tag as string;
            string target = which == "caption" ? selectedFigureSlot.CaptionTarget : selectedFigureSlot.CitationTarget;
            if (string.IsNullOrEmpty(target) || !TryLocateInsight(true, target))
                ShowToast("目标位置已变化或无法唯一定位，请重新核对。");
        }
    }
}

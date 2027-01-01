using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;
using CountPart = Manuscript_guide.Services.ManuscriptInsights.Part;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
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
    }
}

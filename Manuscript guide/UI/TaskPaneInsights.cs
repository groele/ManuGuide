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
            internal bool Selection;
            internal int Page;
        }
        private InsightView statisticsView, figuresView;

        private async Task OpenInsightsAsync(ReviewCommand command)
        {
            bool figures = command == ReviewCommand.RefreshFigures || command == ReviewCommand.CaptionIndex ||
                command == ReviewCommand.CrossLinks || command == ReviewCommand.Literature;
            Visibility = Visibility.Visible;
            ShowPanel(figures ? "figures" : "statistics");
            if (figures)
                figureFilter.SelectedIndex = command == ReviewCommand.CaptionIndex ? 1 :
                    command == ReviewCommand.Literature ? 2 : command == ReviewCommand.CrossLinks ? 3 : 0;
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
            int count = han ? statisticsView.Report.Han : statisticsView.Report.Words;
            string unit = han ? "汉字" : "英文词";
            string remainder = count > limit ? $"超出 {count - limit:N0}" : $"剩余 {limit - count:N0}";
            double percent = 100.0 * count / limit;
            lengthStatus.Text = $"{(statisticsView.Selection ? "选区" : "全文")} {count:N0} / {limit:N0} {unit}　{remainder}";
            lengthProgress.Value = Math.Min(100, percent);
            lengthProgress.Visibility = Visibility.Visible;
        }

        private void ChapterUnit_Changed(object sender, SelectionChangedEventArgs args)
        {
            if (statisticsView != null) RenderInsights(false);
        }

        private void ClearInsights(bool figures, string message = "稿件已切换，请重新读取。")
        {
            if (figures) { figuresView = null; figuresDocument = null; }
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
                var report = await Task.Run(() => ManuscriptInsights.Read(text, figures, authorYear, token), token);
                EnsureOperationDocumentIsActive(doc, token);
                if (!IsCurrentWindow) throw new OperationCanceledException();
                var live = selection ? WordHost.Selection.Range.Duplicate : doc.Content;
                if (live.StoryType != Word.WdStoryType.wdMainTextStory || live.Start != start || live.End != end ||
                    !string.Equals(text, ReadInsightText(live), StringComparison.Ordinal))
                    throw new InvalidOperationException("读取期间稿件或选区已变化，请重新运行。");
                EnsureOperationDocumentIsActive(doc, token);
                var view = new InsightView
                {
                    Snapshot = selection ? null : text, Report = report, Selection = selection,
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
                figuresDetail.Text = $"正文提及　图 {data.CitedFigures:N0}　表 {data.CitedTables:N0}\n" +
                    $"待核对 {AttentionRows(data).Count:N0} 项（含未核验项）";
            }
            else
            {
                if (data.Words == 0 && data.Han > 0) chapterUnit.SelectedIndex = 1;
                else if (data.Han == 0 && data.Words > 0) chapterUnit.SelectedIndex = 0;
                UpdateLengthGoal();
                statisticsTotal.Text = $"英文词 {data.Words:N0}　汉字 {data.Han:N0}";
                statisticsDetail.Text = $"非空白字符 {data.Characters:N0}\n{counts}\n" +
                    $"图题 {data.Figures:N0}　表题 {data.Tables:N0}";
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
                    panel.Children.Add(Label(row.Detail + (total == 0 ? "" : $"　占 {ratio:P1}"), false));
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

        private void CitationFormat_Changed(object sender, SelectionChangedEventArgs args)
        {
            if (figuresView != null) ClearInsights(true, "引文格式已切换，请重新核对。");
        }

        private void FigureFilter_Changed(object sender, SelectionChangedEventArgs args)
        {
            if (figuresView == null) return;
            figuresView.Page = 0;
            RenderInsights(true);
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

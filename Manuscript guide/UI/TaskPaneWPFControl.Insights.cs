using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using CountPart = Manuscript_guide.Services.ManuscriptInsights.Part;
using Tally = Manuscript_guide.Services.ManuscriptInsights.Tally;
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
            internal bool Selection, AuthorYear;
            internal int Page;
        }

        private InsightView statisticsView, figuresView;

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
    }
}

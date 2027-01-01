using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private async void TermStats_Click(object sender, RoutedEventArgs e) =>
            await ShowTermStatsAsync(result => new TermStatisticsView(result).Choose(this));

        internal async Task ShowTermStatsAsync(Func<TermStatistics.Result, string> choose)
        {
            if (!IsIdle) return;
            var restore = CaptureReviewFooter();
            OperationCoordinator.Lease lease = null;
            try
            {
                var doc = GetActiveDocument();
                if (doc == null) return;
                var selection = WordHost.Selection;
                var range = selection.Range;
                int start = range.Start, end = range.End;
                var selectionType = start == end ? Word.WdSelectionType.wdSelectionIP : Word.WdSelectionType.wdSelectionNormal;
                var body = doc.Content;
                int origin = body.Start;
                if (body.End - origin > TermStatistics.MaxChars)
                { ShowToast("正文超过 200 万字符，请分稿统计。"); return; }
                if (range.StoryType != Word.WdStoryType.wdMainTextStory ||
                    start < origin || end > body.End || end < start ||
                    selection.Type != selectionType)
                { ShowToast("请在正文中放置光标或连续选择文字。"); return; }
                var scope = start == end ? null : new ReviewScope(start - origin, end - origin);
                lease = await BeginOperationAsync(doc, OperationKind.TermStats);
                var token = lease.Token;
                btnTermStats.IsEnabled = false;
                txtFooterStatus.Text = "正在统计术语，可随时取消…";
                progressAudit.IsIndeterminate = true;
                await YieldToWordUiAsync(token);
                var snapshot = await DocumentSnapshotBuilder.BuildAsync(doc,
                    SnapshotFeatures.Text | SnapshotFeatures.ProtectedRanges, null, token);
                var result = await Task.Run(() => TermStatistics.Measure(snapshot, scope, token), token);
                bool Current()
                {
                    EnsureOperationDocumentIsActive(doc, token);
                    var currentSelection = WordHost.Selection;
                    var live = currentSelection.Range;
                    return lease.CanReport && live.StoryType == Word.WdStoryType.wdMainTextStory &&
                        live.Start == start && live.End == end && currentSelection.Type == selectionType &&
                        DocumentStateManager.IsSnapshotCurrent(doc, snapshot, out _);
                }
                if (!Current()) { ShowToast("稿件或选区已变化，请重新统计。"); return; }
                string term = choose(result);
                if (string.IsNullOrEmpty(term)) return;
                if (!Current()) { ShowToast("稿件或选区已变化，未添加关键词。"); return; }
                if (!result.Rows.Any(r => r.Forms.ContainsKey(term))) return;
                string input = txtKeywordInput.Text;
                string[] existing = KeywordSearch.ParseTerms(input, out bool clipped);
                if (existing.Contains(term, chkCaseSensitive.IsChecked == true ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase))
                { ShowToast("按当前大小写设置，关键词已存在。"); return; }
                if (clipped || existing.Length >= KeywordSearch.MaxTerms)
                { ShowToast("请先精简关键词列表，再添加术语。"); return; }
                txtKeywordInput.Text = input.Length == 0 ? term : input + Environment.NewLine + term;
                txtKeywordInput.CaretIndex = txtKeywordInput.Text.Length;
                txtKeywordInput.ScrollToEnd();
                ShowToast("已添加到关键词列表，尚未标记正文。");
            }
            catch (OperationCanceledException) { if (lease?.CanReport == true) ShowToast("已取消术语统计。"); }
            catch (Exception) { if (lease?.CanReport != false) ShowToast("无法确认正文或保护范围，请重新统计。"); }
            finally
            {
                bool show = lease?.CanReport == true;
                EndOperation(lease);
                if (!operations.IsClosed)
                {
                    btnTermStats.IsEnabled = true;
                    if (show) restore();
                }
            }
        }

        private static string GetDefaultKeywordColor()
        {
            var colors = SettingsManager.Current.Colors;
            if (colors != null && colors.TryGetValue("keyword", out string saved) &&
                SettingsManager.HexToWdColor(saved) != Word.WdColor.wdColorAutomatic)
                return "#" + saved.TrimStart('#').ToUpperInvariant();
            return ShadingManager.KeywordYellow;
        }

        private void RefreshKeywordColor()
        {
            string color = GetDefaultKeywordColor();
            SetColorPreview(keywordDefaultChip, color);
            txtKeywordDefaultColor.Text = color;
        }

        private void FocusKeywordInput()
        {
            // A new Word task pane is attached to its ElementHost after the ribbon
            // callback. Do not take focus back from another pane or document.
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, new Action(() =>
            {
                if (!IsIdle || !IsCurrentWindow || !txtKeywordInput.IsVisible ||
                    (openModule != null && (!modules.TryGetValue("keyword", out var view) || view != lastModule))) return;
                txtKeywordInput.BringIntoView();
                txtKeywordInput.Focus();
            }));
        }

        internal static bool IsKeywordSearchGesture(Key key, ModifierKeys modifiers) =>
            key == Key.Enter && modifiers == ModifierKeys.Control;

        private async void KeywordInput_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Handled || !IsKeywordSearchGesture(e.Key, Keyboard.Modifiers)) return;
            e.Handled = true;
            if (!e.IsRepeat) await StartKeywordSearchAsync();
        }

        private async void StartKeywordSearch_Click(object sender, RoutedEventArgs e) => await StartKeywordSearchAsync();

        internal async Task StartKeywordSearchAsync()
        {
            if (!IsIdle) return;
            string[] terms = KeywordSearch.ParseTerms(txtKeywordInput.Text, out bool termsWereTruncated);
            if (terms.Length == 0)
            {
                string hint = termsWereTruncated
                    ? $"关键词过长，请输入不超过 {KeywordSearch.MaxTermLength} 个字符的词。"
                    : "请输入至少一个有效关键词。";
                txtSearchStatsResult.Text = hint + " 已保留原标记。";
                boxSearchStats.Visibility = Visibility.Visible;
                txtKeywordInput.Focus();
                ShowToast(hint);
                return;
            }

            bool caseSensitive = chkCaseSensitive.IsChecked == true;
            bool wholeWord = chkWholeWord.IsChecked == true;

            string colorHex = radColorYellow.IsChecked == true ? ShadingManager.KeywordYellow :
                radColorGreen.IsChecked == true ? ShadingManager.KeywordGreen :
                radColorCyan.IsChecked == true ? ShadingManager.KeywordCyan :
                radColorPink.IsChecked == true ? ShadingManager.KeywordPink : GetDefaultKeywordColor();
            Word.WdColor markerColor = SettingsManager.HexToWdColor(colorHex);

            Word.Document doc = null;
            try
            {
                doc = GetActiveDocument();
            }
            catch (Exception)
            {
                ShowToast("无法读取当前文档，请切回稿件后重试。");
                return;
            }

            if (doc == null) { ShowToast("请先打开要检索的文档。"); return; }

            radColorDefault.IsChecked = true;
            OperationCoordinator.Lease operation = null;
            try
            {
                operation = await BeginOperationAsync(doc, OperationKind.Keywords);
                txtFooterStatus.Text = "正在检索关键词并分批标记…";
                await YieldToWordUiAsync(operation.Token);
                await MarkKeywordsAsync(
                    doc,
                    terms,
                    termsWereTruncated,
                    markerColor,
                    caseSensitive,
                    wholeWord,
                    operation.Token);
            }
            catch (OperationCanceledException)
            {
                if (operation?.CanReport != true) return;
                txtSearchStatsResult.Text = "关键词检索已取消；已经完成的标记予以保留。";
                boxSearchStats.Visibility = Visibility.Visible;
            }
            catch (Exception ex)
            {
                if (operation?.CanReport == false) return;
                ShowNotice("关键词查找标记发生错误：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                EndOperation(operation);
            }
        }

        private async Task MarkKeywordsAsync(
            Word.Document doc,
            string[] terms,
            bool termsWereTruncated,
            Word.WdColor markerColor,
            bool caseSensitive,
            bool wholeWord,
            CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            txtSearchStatsResult.Text = "正在读取正文并构建保护区索引...";
            boxSearchStats.Visibility = Visibility.Visible;
            progressAudit.Value = 5;

            var snapshot = await DocumentSnapshotBuilder.BuildAsync(doc,
                SnapshotFeatures.Text | SnapshotFeatures.ProtectedRanges, null, cancellationToken);
            if (!snapshot.IsComplete) throw new InvalidOperationException(string.Join("；", snapshot.Warnings));
            int contentStart = snapshot.ContentStart;
            int contentEnd = snapshot.ContentEnd;
            string rawText = snapshot.FullText;
            progressAudit.Value = 25;
            txtSearchStatsResult.Text = "正在后台匹配关键词…";
            var computation = await Task.Run(() => KeywordSearch.Find(snapshot, terms, termsWereTruncated,
                caseSensitive, wholeWord, cancellationToken), cancellationToken);
            int markedCount = 0;

            EnsureOperationDocumentIsActive(doc, cancellationToken);
            if (computation.MatchesToMark.Count == 0)
            {
                progressAudit.Value = 100;
                string message = computation.WasTruncated || computation.TermsWereTruncated
                    ? "已达查找上限，在已检查范围内没有匹配。已保留原标记。"
                    : "没有找到匹配的关键词。已保留原标记。";
                txtSearchStatsResult.Text = message;
                ShowToast(message);
                return;
            }

            if (!DocumentStateManager.IsSnapshotCurrent(doc, snapshot, out string snapshotReason))
                throw new InvalidOperationException(snapshotReason + "，已保留原标记，请重新查找。");
            progressAudit.Value = 55;
            txtSearchStatsResult.Text = "正在替换上次的关键词标记…";
            var beforeMarkers = new BodyCheckpoint(doc);
            await ShadingManager.ClearModuleShadingAsync(doc, "keyword", cancellationToken);
            const int markerBatchSize = 10;
            int batchEnd = 0;
            for (int batchStart = 0; batchStart < computation.MatchesToMark.Count; batchStart = batchEnd)
            {
                cancellationToken.ThrowIfCancellationRequested();
                EnsureOperationDocumentIsActive(doc, cancellationToken);
                if (!beforeMarkers.Matches(doc))
                    throw new InvalidOperationException("正文在标记时发生变化，已停止。请重新查找。");
                int limit = Math.Min(batchStart + markerBatchSize, computation.MatchesToMark.Count);
                var slice = System.Diagnostics.Stopwatch.StartNew();
                RunWithWordUiPaused(() =>
                {
                    for (int i = batchStart; i < limit; i++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (i > batchStart && slice.ElapsedMilliseconds >= 32) break;
                        batchEnd = i + 1;
                        MultiPatternTextMatch match = computation.MatchesToMark[i];
                        int absoluteStart = contentStart + match.Start;
                        int absoluteEnd = absoluteStart + match.Length;
                        if (absoluteStart < contentStart || absoluteEnd > contentEnd)
                        {
                            continue;
                        }

                        Word.Range range = doc.Range(absoluteStart, absoluteEnd);
                        string expectedText = rawText.Substring(match.Start, match.Length);
                        if (!DocumentScanContext.RangeTextMatches(range, expectedText))
                        {
                            continue;
                        }

                        if (!ShadingManager.CanMarkRange(range)) continue;
                        string issueId = Guid.NewGuid().ToString();
                        if (!string.IsNullOrEmpty(CorrectionTracker.Instance.CreateBookmark(
                            doc,
                            issueId,
                            range,
                            "keyword",
                            true)))
                        {
                            // Matching already used the snapshot's unprotected intervals.
                            range.Shading.BackgroundPatternColor = markerColor;
                            markedCount++;
                        }
                    }
                });

                progressAudit.Value = 55 + batchEnd * 45 / Math.Max(1, computation.MatchesToMark.Count);
                txtSearchStatsResult.Text = $"正在分批创建标记... ({batchEnd}/{computation.MatchesToMark.Count})";
                await YieldToWordUiAsync(cancellationToken);
            }

            progressAudit.Value = 100;
            boxSearchStats.Visibility = Visibility.Visible;
            txtSearchStatsResult.Text = BuildKeywordStatsText(
                computation.TotalCount,
                markedCount,
                computation.FoundByTerm) +
                (computation.WasTruncated ? " 已达到命中统计上限，后续匹配未继续展开。" : string.Empty) +
                (computation.TermsWereTruncated ? " 关键词数量或长度超过安全预算，超出部分未执行。" : string.Empty);
            ShowToast($"关键词检索完成：找到 {computation.TotalCount} 处，已标记 {markedCount} 处。");
        }

        private static string BuildKeywordStatsText(int totalCount, Dictionary<string, int> foundByTerm)
        {
            if (foundByTerm == null || foundByTerm.Count == 0)
            {
                return $"共查找到 {totalCount} 处匹配的关键词。";
            }

            var parts = new List<string>();
            foreach (var item in foundByTerm)
            {
                parts.Add(item.Key + " " + item.Value + "处");
            }

            return $"共查找到 {totalCount} 处匹配的关键词：" + string.Join("；", parts);
        }

        private static string BuildKeywordStatsText(int totalCount, int markedCount, Dictionary<string, int> foundByTerm)
        {
            string baseText = BuildKeywordStatsText(totalCount, foundByTerm);
            if (markedCount >= totalCount)
            {
                return baseText;
            }

            return baseText + $" 为避免大文档卡顿，本次只写入前 {markedCount} 处 Word 高亮；完整命中数已在统计中保留。";
        }
    }
}

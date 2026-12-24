using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static class DocumentSnapshotBuilder
    {
        private const int UiSliceBudgetMilliseconds = 32;
        private const int FormatChunkSize = 8192;
        private const int MaxFindRunsPerFormat = 12000;
        private const int MaxFormatWorkMilliseconds = 30000;

        /// <summary>
        /// Builds a snapshot cooperatively on the captured Word STA context.
        /// Pure string work is moved off-thread; COM enumeration is split into
        /// small slices that yield back to Word's message loop.
        /// </summary>
        public static async Task<DocumentSnapshot> BuildAsync(
            Document doc,
            SnapshotFeatures features,
            IProgress<int> progress,
            CancellationToken cancellationToken)
        {
            var text = await ReadBaseAsync(doc, features, progress, cancellationToken);
            return await CompleteFormattingAsync(doc, text, features, null, progress, cancellationToken);
        }

        internal const SnapshotFeatures FontFeatures = SnapshotFeatures.Italics |
            SnapshotFeatures.Subscripts | SnapshotFeatures.Superscripts;

        internal static async Task<DocumentSnapshot> ReadBaseAsync(
            Document doc, SnapshotFeatures features, IProgress<int> progress, CancellationToken cancellationToken)
        {
            if (doc == null)
            {
                return new DocumentSnapshot();
            }

            cancellationToken.ThrowIfCancellationRequested();
            var warnings = new List<string>();

            int contentStart;
            int contentEnd;
            string rawText;
            bool wasDocumentSaved = false;
            DateTime sourceFileWriteTimeUtc = DateTime.MinValue;
            try
            {
                Range content = doc.Content;
                contentStart = content.Start;
                contentEnd = content.End;
                rawText = content.Text ?? string.Empty;
                wasDocumentSaved = doc.Saved;
                if (wasDocumentSaved)
                    DocumentStateManager.TryGetStamp(doc.FullName, out sourceFileWriteTimeUtc);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("无法读取 Word 正文，已停止扫描。", ex);
            }

            progress?.Report(8);
            await YieldToWordAsync(cancellationToken);

            string sourceText = rawText;
            var fieldRanges = new List<ProtectedTextRange>();
            rawText = await ReadPositionedTextAsync(doc, sourceText, contentStart, contentEnd,
                fieldRanges, cancellationToken);
            List<ParagraphRange> paragraphs = (features & SnapshotFeatures.Paragraphs) != 0
                ? await Task.Run(() => BuildParagraphs(rawText, cancellationToken), cancellationToken)
                : new List<ParagraphRange>();

            progress?.Report(14);
            cancellationToken.ThrowIfCancellationRequested();

            List<ProtectedTextRange> protectedRanges = (features & SnapshotFeatures.ProtectedRanges) != 0
                ? await ProtectedRangeService.GetProtectedRangesAsync(doc, rawText, cancellationToken, warnings, fieldRanges)
                : new List<ProtectedTextRange>();
            var protectedIndex = new ProtectedRangeIndex(protectedRanges);

            List<SnapshotTextSpan> scannableRanges = await Task.Run(
                () => BuildScannableRanges(rawText.Length, protectedRanges, contentStart, cancellationToken),
                cancellationToken);

            progress?.Report(30);
            await YieldToWordAsync(cancellationToken);

            var omaths = (features & SnapshotFeatures.OMaths) != 0
                ? await BuildOMathIndexAsync(doc, contentStart, 30, 34, progress, cancellationToken, warnings)
                : FormattingIndex.Empty;
            cancellationToken.ThrowIfCancellationRequested();
            var result = new DocumentSnapshot
            {
                ContentStart = contentStart,
                ContentEnd = contentEnd,
                Features = features & ~FontFeatures,
                IsComplete = warnings.Count == 0,
                Warnings = warnings,
                WasDocumentSaved = wasDocumentSaved,
                SourceFileWriteTimeUtc = sourceFileWriteTimeUtc,
                SourceText = sourceText,
                FullText = rawText,
                Paragraphs = paragraphs,
                ScannableRanges = scannableRanges,
                ProtectedRanges = protectedIndex,
                OMaths = omaths
            };
            DocumentStateManager.BindOwner(result, doc);
            return result;
        }

        // Return a separate snapshot. Text-only workers may still be reading
        // the base snapshot while Word is collecting these formatting indexes.
        internal static async Task<DocumentSnapshot> CompleteFormattingAsync(
            Document doc, DocumentSnapshot source, SnapshotFeatures features, string module,
            IProgress<int> progress, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if ((features & FontFeatures) == 0 || doc == null) return source;

            var plan = module == null ? null : await Task.Run(
                () => FormattingQueryPlan.Create(source, module, token), token);
            token.ThrowIfCancellationRequested();
            var snapshot = source.WithFormatting(features, plan, module);
            DocumentStateManager.BindOwner(snapshot, doc);
            bool sparse = snapshot.FormattingScope != null;
            var spans = snapshot.ScannableRanges;
            int start = snapshot.ContentStart;
            var warnings = snapshot.Warnings;
            if ((features & SnapshotFeatures.Italics) != 0)
                snapshot.Italics = await BuildFormattingIndexAsync(doc, start,
                    sparse ? plan.Italics : spans, FormattingType.Italic, 35, 65, progress, token, warnings);
            if ((features & SnapshotFeatures.Subscripts) != 0)
                snapshot.Subscripts = await BuildFormattingIndexAsync(doc, start,
                    sparse ? plan.Subscripts : spans, FormattingType.Subscript, 65, 95, progress, token, warnings);
            if ((features & SnapshotFeatures.Superscripts) != 0)
                snapshot.Superscripts = await BuildFormattingIndexAsync(doc, start,
                    spans, FormattingType.Superscript, 95, 99, progress, token, warnings);
            token.ThrowIfCancellationRequested();
            snapshot.IsComplete = source.IsComplete && warnings.Count == 0;
            return snapshot;
        }

        // Word CPs include field delimiters, instructions and results, whereas
        // Range.Text normally returns only results. Read the gaps once and leave
        // field instructions masked, without ever scanning Zotero JSON as prose.
        internal static async Task<string> ReadPositionedTextAsync(Document doc, string source,
            int start, int end, List<ProtectedTextRange> fields, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            int length = end - start;
            var collection = doc.Fields;
            int count = collection.Count;
            if (count == 0) return NormalizeGap(source, length);
            bool protectReferences = ProtectedRangeService.IsReferenceProtectionEnabled();
            bool inspectCode = ProtectedRangeService.IsFormulaProtectionEnabled() &&
                (!protectReferences || ProtectedRangeService.ShouldMarkSkippedFormulaRegions());
            var buffer = new System.Text.StringBuilder(length);
            var slice = Stopwatch.StartNew();
            int cursor = start;
            for (int i = 1; i <= count; i++)
            {
                token.ThrowIfCancellationRequested();
                // Nested fields continue early. Yield before the next field so
                // a long chain of nested fields cannot monopolize the STA.
                if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    await YieldToWordAsync(token);
                    slice.Restart();
                }
                var field = collection[i];
                var code = field.Code;
                var result = field.Result;
                int left = code.Start - 1;
                int right = result.End + 1;
                if (left < cursor && right <= cursor) continue; // nested field
                if (left < cursor || right <= left || right > end)
                    throw new InvalidOperationException("域边界无法验证，请刷新文档后重试。");
                if (left > cursor)
                    buffer.Append(NormalizeGap(doc.Range(cursor, left).Text, left - cursor));
                bool formula = inspectCode && ProtectedRangeService.IsFormulaCode(code.Text);
                if (protectReferences || formula)
                {
                    fields.Add(new ProtectedTextRange { Start = left, End = right,
                        Source = formula ? "formula-field" : "word-field" });
                    buffer.Append('\u0001', right - left);
                }
                else
                {
                    int resultStart = result.Start;
                    fields.Add(new ProtectedTextRange { Start = left, End = resultStart, Source = "field-code" });
                    fields.Add(new ProtectedTextRange { Start = right - 1, End = right, Source = "field-end" });
                    buffer.Append('\u0001', resultStart - left);
                    buffer.Append(NormalizeGap(result.Text, right - 1 - resultStart));
                    buffer.Append('\u0001');
                }
                cursor = right;
            }
            token.ThrowIfCancellationRequested();
            if (cursor < end) buffer.Append(NormalizeGap(doc.Range(cursor, end).Text, end - cursor));
            if (buffer.Length != length) throw new InvalidOperationException("Word 正文坐标校验失败。");
            return buffer.ToString();
        }

        private static string NormalizeGap(string text, int length)
        {
            string gap = (text ?? string.Empty).Replace("\r\a", "\r");
            if (gap.Length != length)
                throw new InvalidOperationException($"Word 文本与位置数不符（{gap.Length}/{length}），已停止以免错位修改。");
            return gap;
        }

        private static List<ParagraphRange> BuildParagraphs(string rawText, CancellationToken token)
        {
            var paragraphs = new List<ParagraphRange>();
            int start = 0;
            while (start < rawText.Length)
            {
                if ((paragraphs.Count & 255) == 0) token.ThrowIfCancellationRequested();
                int next = rawText.IndexOf('\r', start);
                int end = next < 0 ? rawText.Length : next + 1;
                paragraphs.Add(new ParagraphRange { Start = start, End = end });
                start = end;
            }
            return paragraphs;
        }

        private enum FormattingType
        {
            Italic,
            Subscript,
            Superscript
        }

        private static List<SnapshotTextSpan> BuildScannableRanges(
            int textLength,
            List<ProtectedTextRange> protectedRanges,
            int contentStart, CancellationToken token)
        {
            var spans = new List<SnapshotTextSpan>();
            if (textLength <= 0)
            {
                return spans;
            }

            int cursor = 0;
            if (protectedRanges != null)
            {
                foreach (ProtectedTextRange range in protectedRanges)
                {
                    token.ThrowIfCancellationRequested();
                    int start = Math.Max(0, Math.Min(textLength, range.Start - contentStart));
                    int end = Math.Max(start, Math.Min(textLength, range.End - contentStart));
                    if (cursor < start)
                    {
                        spans.Add(new SnapshotTextSpan { Start = cursor, End = start });
                    }
                    cursor = Math.Max(cursor, end);
                }
            }

            if (cursor < textLength)
            {
                spans.Add(new SnapshotTextSpan { Start = cursor, End = textLength });
            }

            return spans;
        }

        private static async Task<FormattingIndex> BuildFormattingIndexAsync(
            Document doc,
            int contentStart,
            IReadOnlyList<SnapshotTextSpan> spans,
            FormattingType type,
            int progressStart,
            int progressEnd,
            IProgress<int> progress,
            CancellationToken cancellationToken,
            ICollection<string> warnings)
        {
            var index = new FormattingIndex();
            if (doc == null || spans.Count == 0)
            {
                return index;
            }

            try
            {
                // Never query Font on the entire story. In a large mixed document
                // that first COM call alone can block the STA before any yield.
                var slice = Stopwatch.StartNew();
                long workMs = 0;
                int runs = 0;
                int lastProgress = -1;
                foreach (var span in spans)
                for (int chunkStart = contentStart + span.Start; chunkStart < contentStart + span.End; chunkStart += FormatChunkSize)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (workMs + slice.ElapsedMilliseconds >= MaxFormatWorkMilliseconds)
                        throw new TimeoutException("格式检查已达时限，请分专项检查。");
                    int chunkEnd = Math.Min(contentStart + span.End, chunkStart + FormatChunkSize);
                    Range range = doc.Range(chunkStart, chunkEnd);
                    int chunkFormat = ReadFormattingValue(range, type);
                    if (chunkFormat == 1 || chunkFormat == -1)
                    {
                        index.AddRange(chunkStart - contentStart, chunkEnd - contentStart);
                    }
                    else if (chunkFormat != 0)
                    {
                        int cursor = chunkStart;
                        Find find = ConfigureFormattingFind(range, type);
                        while (cursor < chunkEnd)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (runs >= MaxFindRunsPerFormat ||
                                workMs + slice.ElapsedMilliseconds >= MaxFormatWorkMilliseconds)
                                throw new TimeoutException("格式过于密集，已达到检索上限。请分专项检查。");
                            if (!find.Execute()) break;
                            int start = range.Start;
                            int end = range.End;
                            if (start >= chunkEnd) break;
                            if (start < cursor || end <= start)
                                throw new InvalidOperationException($"Word 查找未前进 ({cursor}, {start}–{end})。");
                            end = Math.Min(end, chunkEnd);
                            index.AddRange(start - contentStart, end - contentStart);
                            runs++;
                            cursor = end;
                            if (cursor == chunkEnd) break;
                            range.SetRange(cursor, chunkEnd);
                            // Keep this Range's configured Find until another UI
                            // turn can change Word's shared search settings.
                            if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                            {
                                workMs += slice.ElapsedMilliseconds;
                                await YieldToWordAsync(cancellationToken);
                                slice.Restart();
                                find = ConfigureFormattingFind(range, type);
                            }
                        }
                    }

                    int completed = chunkEnd - contentStart;
                    int percent = progressStart + (int)((long)completed * (progressEnd - progressStart) /
                        spans[spans.Count - 1].End);
                    if (percent > lastProgress) progress?.Report(lastProgress = percent);
                    if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                    {
                        workMs += slice.ElapsedMilliseconds;
                        await YieldToWordAsync(cancellationToken);
                        slice.Restart();
                    }
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Failed to build formatting index for {type}: " + ex.Message);
                warnings?.Add($"{type} 格式索引未完整建立：{ex.Message}");
            }

            index.SortAndMerge();
            return index;
        }

        private static int ReadFormattingValue(Range range, FormattingType type)
        {
            switch (type)
            {
                case FormattingType.Italic:
                    return range.Font.Italic;
                case FormattingType.Subscript:
                    return range.Font.Subscript;
                case FormattingType.Superscript:
                    return range.Font.Superscript;
                default:
                    return 0;
            }
        }

        private static Find ConfigureFormattingFind(Range range, FormattingType type)
        {
            Find find = range.Find;
            find.ClearFormatting();
            switch (type)
            {
                case FormattingType.Italic:
                    find.Font.Italic = 1;
                    break;
                case FormattingType.Subscript:
                    find.Font.Subscript = 1;
                    break;
                case FormattingType.Superscript:
                    find.Font.Superscript = 1;
                    break;
            }

            find.Text = string.Empty;
            find.Forward = true;
            find.Format = true;
            find.Wrap = WdFindWrap.wdFindStop;
            find.MatchWildcards = false;
            return find;
        }

        private static async Task<FormattingIndex> BuildOMathIndexAsync(
            Document doc,
            int contentStart,
            int progressStart,
            int progressEnd,
            IProgress<int> progress,
            CancellationToken cancellationToken,
            ICollection<string> warnings)
        {
            var index = new FormattingIndex();
            try
            {
                var collection = doc.OMaths;
                int count = collection.Count;
                Stopwatch sliceWatch = Stopwatch.StartNew();
                for (int i = 1; i <= count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    Range range = collection[i].Range;
                    index.AddRange(range.Start - contentStart, range.End - contentStart);
                    if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                    {
                        progress?.Report(progressStart + i * (progressEnd - progressStart) / Math.Max(1, count));
                        await YieldToWordAsync(cancellationToken);
                        sliceWatch.Restart();
                    }
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Failed to build OMath index: " + ex.Message);
                warnings?.Add("Word 公式索引未完整建立：" + ex.Message);
            }

            index.SortAndMerge();
            progress?.Report(progressEnd);
            return index;
        }

        private static async Task YieldToWordAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await System.Windows.Threading.Dispatcher.Yield(
                System.Windows.Threading.DispatcherPriority.Background);
            cancellationToken.ThrowIfCancellationRequested();
        }
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;
using Step = Manuscript_guide.Services.WordScanTimings.Stage;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static partial class DocumentSnapshotBuilder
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
            Document doc, SnapshotFeatures features, IProgress<int> progress, CancellationToken cancellationToken,
            WordScanTimings timing = null)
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
                timing?.Mark(Step.ContentBounds);
                Range content = doc.Content;
                contentStart = content.Start;
                contentEnd = content.End;
                cancellationToken.ThrowIfCancellationRequested();
                timing?.Mark(Step.ContentText);
                rawText = content.Text ?? string.Empty;
                cancellationToken.ThrowIfCancellationRequested();
                timing?.Mark(Step.SavedState);
                wasDocumentSaved = doc.Saved;
                if (wasDocumentSaved)
                    DocumentStateManager.TryGetStamp(doc.FullName, out sourceFileWriteTimeUtc);
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                throw new InvalidOperationException("无法读取 Word 正文，已停止扫描。", ex);
            }

            progress?.Report(8);
            await YieldToWordAsync(cancellationToken, timing);

            timing?.Mark(Step.Fields);
            string sourceText = rawText;
            var fieldRanges = new List<ProtectedTextRange>();
            rawText = await ReadPositionedTextAsync(doc, sourceText, contentStart, contentEnd,
                fieldRanges, cancellationToken);
            progress?.Report(14);
            cancellationToken.ThrowIfCancellationRequested();

            // Populate both views from the very same Word ranges, even when
            // protection is disabled and only the scanner needs the index.
            timing?.Mark(Step.Protection);
            var equations = (features & SnapshotFeatures.OMaths) != 0 ? new FormattingIndex() : null;
            var protectedRanges = (features & SnapshotFeatures.ProtectedRanges) != 0
                ? await ProtectedRangeService.GetProtectedRangesAsync(doc, rawText, cancellationToken, warnings, fieldRanges, equations)
                : new List<ProtectedTextRange>();
            if (equations != null && (features & SnapshotFeatures.ProtectedRanges) == 0)
                await ProtectedRangeService.ReadNativeEquationsAsync(doc, contentStart, null, equations, cancellationToken, warnings);
            var protectedIndex = new ProtectedRangeIndex(protectedRanges);

            // Build both managed text indexes on the same worker. Scheduling
            // the paragraph pass separately adds a needless return to Word.
            timing?.Mark(Step.TextIndex);
            var textIndex = await Task.Run(() => (
                Paragraphs: (features & SnapshotFeatures.Paragraphs) != 0
                    ? BuildParagraphs(rawText, cancellationToken) : new List<ParagraphRange>(),
                Scannable: BuildScannableRanges(rawText.Length, protectedRanges, contentStart, cancellationToken)),
                cancellationToken);

            progress?.Report(30);
            await YieldToWordAsync(cancellationToken, timing);

            progress?.Report(34);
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
                Paragraphs = textIndex.Paragraphs,
                ScannableRanges = textIndex.Scannable,
                ProtectedRanges = protectedIndex,
                OMaths = equations ?? FormattingIndex.Empty
            };
            DocumentStateManager.BindOwner(result, doc);
            return result;
        }

        // Return a separate snapshot. Text-only workers may still be reading
        // the base snapshot while Word is collecting these formatting indexes.
        internal static async Task<DocumentSnapshot> CompleteFormattingAsync(
            Document doc, DocumentSnapshot source, SnapshotFeatures features, string module,
            IProgress<int> progress, CancellationToken token, WordScanTimings timing = null)
        {
            token.ThrowIfCancellationRequested();
            if ((features & FontFeatures) == 0 || doc == null) return source;

            timing?.Mark(Step.FontPlan);
            var plan = module == null ? null : await Task.Run(
                () => FormattingQueryPlan.Create(source, module, token), token);
            timing?.Mark(Step.Other);
            token.ThrowIfCancellationRequested();
            var snapshot = source.WithFormatting(features, plan, module);
            DocumentStateManager.BindOwner(snapshot, doc);
            bool sparse = snapshot.FormattingScope != null;
            var spans = snapshot.ScannableRanges;
            int start = snapshot.ContentStart;
            var warnings = snapshot.Warnings;
            // A full sweep visits exactly the same chunks for both properties.
            // Read them from the same Font while it is on this STA. Sparse
            // plans have independent candidates and retain their own probes.
            const SnapshotFeatures paired = SnapshotFeatures.Italics | SnapshotFeatures.Subscripts;
            var uniform = !sparse && (features & paired) == paired ? new UniformSubscripts() : null;
            if ((features & SnapshotFeatures.Italics) != 0)
                snapshot.Italics = await BuildFormattingIndexAsync(doc, start,
                    sparse ? plan.Italics : spans, FormattingType.Italic, 35, 65, progress, token, warnings,
                    timing, sparse ? spans : null, uniform);
            if ((features & SnapshotFeatures.Subscripts) != 0)
                snapshot.Subscripts = await BuildFormattingIndexAsync(doc, start,
                    sparse ? plan.Subscripts : spans, FormattingType.Subscript, 65, 95, progress, token, warnings,
                    timing, sparse ? spans : null, uniform);
            if ((features & SnapshotFeatures.Superscripts) != 0)
                snapshot.Superscripts = await BuildFormattingIndexAsync(doc, start,
                    spans, FormattingType.Superscript, 95, 99, progress, token, warnings, timing);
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
            if (start < 0 || end < start)
                throw new InvalidOperationException("Word 正文边界无效，已停止扫描。");
            var collection = doc.Fields;
            int count = collection.Count;
            if (count == 0) return NormalizeGap(source, length);
            bool protectReferences = ProtectedRangeService.IsReferenceProtectionEnabled();
            bool inspectCode = ProtectedRangeService.IsFormulaProtectionEnabled() &&
                (!protectReferences || ProtectedRangeService.ShouldMarkSkippedFormulaRegions());
            var buffer = new System.Text.StringBuilder(length);
            var slice = Stopwatch.StartNew();
            int cursor = start, outerStart = -1;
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
                // Result-less fields (XE, TC, SET, RD, TA, PRIVATE) return null for field.Result.
                int right = result == null ? code.End + 1 : result.End + 1;
                if (!StartsOuterField(start, end, outerStart, cursor, left, right)) continue;
                outerStart = left;
                if (left > cursor)
                    buffer.Append(NormalizeGap(doc.Range(cursor, left).Text, left - cursor));
                bool formula = inspectCode && ProtectedRangeService.IsFormulaCode(code.Text);
                if (result == null)
                {
                    fields.Add(new ProtectedTextRange { Start = left, End = right, Source = "field-code" });
                    buffer.Append('\u0001', right - left);
                }
                else if (protectReferences || formula || result.Fields.Count > 0)
                {
                    fields.Add(new ProtectedTextRange { Start = left, End = right,
                        Source = formula ? "formula-field" : "word-field" });
                    buffer.Append('\u0001', right - left);
                }
                else
                {
                    int resultStart = result.Start;
                    if (resultStart <= left || resultStart >= right)
                        throw new InvalidOperationException("域结果坐标无效，请重新检查。");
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

        // Skip a nested field only if its entire interval belongs to the last
        // outer field. A stale, reversed or out-of-order interval is not nested.
        internal static bool StartsOuterField(int origin, int limit, int outerStart, int cursor, int left, int right)
        {
            if (left < origin || right <= left || right > limit ||
                (left < cursor && (outerStart < origin || left <= outerStart || right >= cursor)))
                throw new InvalidOperationException("域边界无法验证，请刷新文档后重试。");
            return left >= cursor;
        }

        private static string NormalizeGap(string text, int length)
        {
            string gap = (text ?? string.Empty).Replace("\r\a", "\r");
            if (gap.Length != length)
                throw new InvalidOperationException(
                    $"Word 文本与位置数不符（{gap.Length}/{length}），文档可能包含隐藏文字或未决修订。请在 Word 中显示隐藏文字或处理修订后重试。");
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

        private static async Task YieldToWordAsync(CancellationToken cancellationToken, WordScanTimings timing = null)
        {
            cancellationToken.ThrowIfCancellationRequested();
            timing?.Mark(Step.Dispatcher);
            await System.Windows.Threading.Dispatcher.Yield(
                System.Windows.Threading.DispatcherPriority.Background);
            timing?.Mark(Step.Other);
            cancellationToken.ThrowIfCancellationRequested();
        }
    }
}

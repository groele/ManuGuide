using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static class DocumentSnapshotBuilder
    {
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
                if (wasDocumentSaved && !string.IsNullOrEmpty(doc.FullName) && File.Exists(doc.FullName))
                {
                    sourceFileWriteTimeUtc = File.GetLastWriteTimeUtc(doc.FullName);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Failed to read document basic properties: " + ex.Message);
                return new DocumentSnapshot();
            }

            progress?.Report(8);
            await YieldToWordAsync(cancellationToken);

            List<ParagraphRange> paragraphs = (features & SnapshotFeatures.Paragraphs) != 0
                ? await Task.Run(() => BuildParagraphs(rawText, contentStart), cancellationToken)
                : new List<ParagraphRange>();

            progress?.Report(14);
            cancellationToken.ThrowIfCancellationRequested();

            List<ProtectedTextRange> protectedRanges = (features & SnapshotFeatures.ProtectedRanges) != 0
                ? await ProtectedRangeService.GetProtectedRangesAsync(doc, rawText, cancellationToken, warnings)
                : new List<ProtectedTextRange>();
            var protectedIndex = new ProtectedRangeIndex(protectedRanges);

            List<SnapshotTextSpan> scannableRanges = await Task.Run(
                () => BuildScannableRanges(rawText.Length, protectedRanges, contentStart),
                cancellationToken);

            progress?.Report(30);
            await YieldToWordAsync(cancellationToken);

            FormattingIndex italics = FormattingIndex.Empty;
            FormattingIndex subscripts = FormattingIndex.Empty;
            FormattingIndex superscripts = FormattingIndex.Empty;
            FormattingIndex omaths = FormattingIndex.Empty;

            int stageCount = 0;
            if ((features & SnapshotFeatures.Italics) != 0) stageCount++;
            if ((features & SnapshotFeatures.Subscripts) != 0) stageCount++;
            if ((features & SnapshotFeatures.Superscripts) != 0) stageCount++;
            if ((features & SnapshotFeatures.OMaths) != 0) stageCount++;
            int stageIndex = 0;

            if ((features & SnapshotFeatures.Italics) != 0)
            {
                int start = 30 + stageIndex * 69 / Math.Max(1, stageCount);
                int end = 30 + (++stageIndex) * 69 / Math.Max(1, stageCount);
                italics = await BuildFormattingIndexAsync(
                    doc, contentStart, contentEnd, FormattingType.Italic, start, end, progress, cancellationToken, warnings);
            }
            if ((features & SnapshotFeatures.Subscripts) != 0)
            {
                int start = 30 + stageIndex * 69 / Math.Max(1, stageCount);
                int end = 30 + (++stageIndex) * 69 / Math.Max(1, stageCount);
                subscripts = await BuildFormattingIndexAsync(
                    doc, contentStart, contentEnd, FormattingType.Subscript, start, end, progress, cancellationToken, warnings);
            }
            if ((features & SnapshotFeatures.Superscripts) != 0)
            {
                int start = 30 + stageIndex * 69 / Math.Max(1, stageCount);
                int end = 30 + (++stageIndex) * 69 / Math.Max(1, stageCount);
                superscripts = await BuildFormattingIndexAsync(
                    doc, contentStart, contentEnd, FormattingType.Superscript, start, end, progress, cancellationToken, warnings);
            }
            if ((features & SnapshotFeatures.OMaths) != 0)
            {
                int start = 30 + stageIndex * 69 / Math.Max(1, stageCount);
                int end = 30 + (++stageIndex) * 69 / Math.Max(1, stageCount);
                omaths = await BuildOMathIndexAsync(
                    doc, contentStart, start, end, progress, cancellationToken, warnings);
            }

            progress?.Report(100);
            return new DocumentSnapshot
            {
                ContentStart = contentStart,
                ContentEnd = contentEnd,
                Features = features,
                IsComplete = warnings.Count == 0,
                Warnings = warnings,
                WasDocumentSaved = wasDocumentSaved,
                SourceFileWriteTimeUtc = sourceFileWriteTimeUtc,
                FullText = rawText,
                Paragraphs = paragraphs,
                ScannableRanges = scannableRanges,
                ProtectedRanges = protectedIndex,
                Italics = italics,
                Subscripts = subscripts,
                Superscripts = superscripts,
                OMaths = omaths
            };
        }

        private static List<ParagraphRange> BuildParagraphs(string rawText, int contentStart)
        {
            var paragraphs = new List<ParagraphRange>();
            if (string.IsNullOrEmpty(rawText))
            {
                return paragraphs;
            }

            try
            {
                int start = 0;
                while (start < rawText.Length)
                {
                    int nextBreak = rawText.IndexOf('\r', start);
                    int end = nextBreak >= 0 ? nextBreak + 1 : rawText.Length;
                    if (end > start)
                    {
                        paragraphs.Add(new ParagraphRange
                        {
                            Start = start,
                            End = end
                        });
                    }

                    start = end;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Failed to build paragraphs: " + ex.Message);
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
            int contentStart)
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
            int contentEnd,
            FormattingType type,
            int progressStart,
            int progressEnd,
            IProgress<int> progress,
            CancellationToken cancellationToken,
            ICollection<string> warnings)
        {
            var index = new FormattingIndex();
            if (doc == null || contentEnd <= contentStart)
            {
                return index;
            }

            try
            {
                Range entireRange = doc.Range(contentStart, contentEnd);
                int overallFormat = ReadFormattingValue(entireRange, type);
                if (overallFormat == 0)
                {
                    progress?.Report(progressEnd);
                    return index;
                }

                if (overallFormat == 1 || overallFormat == -1)
                {
                    index.AddRange(0, contentEnd - contentStart);
                    index.SortAndMerge();
                    progress?.Report(progressEnd);
                    return index;
                }

                // Limiting native Find to bounded ranges prevents one call from
                // monopolizing Word for an entire very large document.
                const int chunkSize = 65536;
                for (int chunkStart = contentStart; chunkStart < contentEnd; chunkStart += chunkSize)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int chunkEnd = Math.Min(contentEnd, chunkStart + chunkSize);
                    Range range = doc.Range(chunkStart, chunkEnd);
                    int chunkFormat = ReadFormattingValue(range, type);

                    if (chunkFormat == 1 || chunkFormat == -1)
                    {
                        index.AddRange(chunkStart - contentStart, chunkEnd - contentStart);
                    }
                    else if (chunkFormat != 0)
                    {
                        ConfigureFormattingFind(range, type);
                        int guard = 0;
                        while (range.Find.Execute())
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            index.AddRange(range.Start - contentStart, range.End - contentStart);

                            int nextStart = Math.Max(range.End, range.Start + 1);
                            if (nextStart >= chunkEnd)
                            {
                                break;
                            }

                            range.SetRange(nextStart, chunkEnd);
                            ConfigureFormattingFind(range, type);

                            // Yield regularly even when a document contains a
                            // very large number of alternating formatting runs.
                            guard++;
                            if ((guard & 63) == 0)
                            {
                                await YieldToWordAsync(cancellationToken);
                            }
                        }
                    }

                    int completed = chunkEnd - contentStart;
                    int total = Math.Max(1, contentEnd - contentStart);
                    progress?.Report(progressStart + completed * (progressEnd - progressStart) / total);
                    await YieldToWordAsync(cancellationToken);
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

        private static void ConfigureFormattingFind(Range range, FormattingType type)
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
                int count = doc.OMaths.Count;
                for (int i = 1; i <= count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    OMath omath = doc.OMaths[i];
                    index.AddRange(omath.Range.Start - contentStart, omath.Range.End - contentStart);
                    if ((i & 63) == 0)
                    {
                        progress?.Report(progressStart + i * (progressEnd - progressStart) / Math.Max(1, count));
                        await YieldToWordAsync(cancellationToken);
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
            await Task.Yield();
            cancellationToken.ThrowIfCancellationRequested();
        }

        private static FormattingIndex BuildFormattingIndex(Document doc, int contentStart, FormattingType type)
        {
            var index = new FormattingIndex();
            if (doc == null)
            {
                return index;
            }

            try
            {
                Range entireRange = doc.Content;
                if (entireRange == null)
                {
                    return index;
                }

                // High performance check: Word font property returns 0 (false) if no characters in the range have the formatting
                int overallFormat = 0;
                switch (type)
                {
                    case FormattingType.Italic:
                        overallFormat = entireRange.Font.Italic;
                        break;
                    case FormattingType.Subscript:
                        overallFormat = entireRange.Font.Subscript;
                        break;
                    case FormattingType.Superscript:
                        overallFormat = entireRange.Font.Superscript;
                        break;
                }

                if (overallFormat == 0)
                {
                    // No formatting of this type exists in the document
                    return index;
                }

                if (overallFormat == 1 || overallFormat == -1)
                {
                    // Entire document has this formatting
                    index.AddRange(entireRange.Start - contentStart, entireRange.End - contentStart);
                    index.SortAndMerge();
                    return index;
                }

                Range r = doc.Content;
                r.Find.ClearFormatting();
                
                switch (type)
                {
                    case FormattingType.Italic:
                        r.Find.Font.Italic = 1;
                        break;
                    case FormattingType.Subscript:
                        r.Find.Font.Subscript = 1;
                        break;
                    case FormattingType.Superscript:
                        r.Find.Font.Superscript = 1;
                        break;
                }

                r.Find.Text = "";
                r.Find.Forward = true;
                r.Find.Format = true;
                r.Find.Wrap = WdFindWrap.wdFindStop;

                int matches = 0;
                const int maxFormattingMatches = 5000;

                while (r.Find.Execute())
                {
                    int start = r.Start - contentStart;
                    int end = r.End - contentStart;
                    index.AddRange(start, end);

                    matches++;
                    if (matches >= maxFormattingMatches)
                    {
                        System.Diagnostics.Debug.WriteLine($"Reached max formatting matches limit ({maxFormattingMatches}) for {type}");
                        break;
                    }

                    int nextStart = Math.Max(r.End, r.Start + 1);
                    if (nextStart >= doc.Content.End)
                    {
                        break;
                    }

                    r.SetRange(nextStart, doc.Content.End);
                    r.Find.ClearFormatting();
                    
                    switch (type)
                    {
                        case FormattingType.Italic:
                            r.Find.Font.Italic = 1;
                            break;
                        case FormattingType.Subscript:
                            r.Find.Font.Subscript = 1;
                            break;
                        case FormattingType.Superscript:
                            r.Find.Font.Superscript = 1;
                            break;
                    }

                    r.Find.Text = "";
                    r.Find.Forward = true;
                    r.Find.Format = true;
                    r.Find.Wrap = WdFindWrap.wdFindStop;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to build formatting index for {type}: " + ex.Message);
            }

            index.SortAndMerge();
            return index;
        }

        private static FormattingIndex BuildOMathIndex(Document doc, int contentStart)
        {
            var index = new FormattingIndex();
            if (doc == null)
            {
                return index;
            }

            try
            {
                if (doc.OMaths.Count == 0)
                {
                    return index;
                }

                foreach (OMath omath in doc.OMaths)
                {
                    index.AddRange(omath.Range.Start - contentStart, omath.Range.End - contentStart);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Failed to build OMath index: " + ex.Message);
            }

            index.SortAndMerge();
            return index;
        }
    }
}

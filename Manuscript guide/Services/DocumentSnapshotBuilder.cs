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
        public static DocumentSnapshot Build(Document doc)
        {
            if (doc == null)
            {
                return new DocumentSnapshot();
            }

            // Must run on STA thread. This builds the immutable memory representation of the document.
            int contentStart = 0;
            int contentEnd = 0;
            string rawText = string.Empty;

            try
            {
                contentStart = doc.Content.Start;
                contentEnd = doc.Content.End;
                rawText = doc.Content.Text ?? string.Empty;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Failed to read document basic properties: " + ex.Message);
            }

            var paragraphs = BuildParagraphs(rawText, contentStart);
            var protectedRanges = ProtectedRangeService.GetProtectedRanges(doc, rawText);
            var protectedIndex = new ProtectedRangeIndex(protectedRanges);

            var italics = BuildFormattingIndex(doc, contentStart, FormattingType.Italic);
            var subscripts = BuildFormattingIndex(doc, contentStart, FormattingType.Subscript);
            var superscripts = BuildFormattingIndex(doc, contentStart, FormattingType.Superscript);
            var omaths = BuildOMathIndex(doc, contentStart);

            return new DocumentSnapshot
            {
                ContentStart = contentStart,
                ContentEnd = contentEnd,
                FullText = rawText,
                ScannableText = ProtectedRangeService.MaskProtectedText(rawText, protectedRanges, contentStart),
                Paragraphs = paragraphs,
                ProtectedRanges = protectedIndex,
                Italics = italics,
                Subscripts = subscripts,
                Superscripts = superscripts,
                OMaths = omaths
            };
        }

        /// <summary>
        /// Builds a snapshot cooperatively on the captured Word STA context.
        /// Pure string work is moved off-thread; COM enumeration is split into
        /// small slices that yield back to Word's message loop.
        /// </summary>
        public static async Task<DocumentSnapshot> BuildAsync(
            Document doc,
            IProgress<int> progress,
            CancellationToken cancellationToken)
        {
            if (doc == null)
            {
                return new DocumentSnapshot();
            }

            cancellationToken.ThrowIfCancellationRequested();

            int contentStart;
            int contentEnd;
            string rawText;
            try
            {
                Range content = doc.Content;
                contentStart = content.Start;
                contentEnd = content.End;
                rawText = content.Text ?? string.Empty;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Failed to read document basic properties: " + ex.Message);
                return new DocumentSnapshot();
            }

            progress?.Report(8);
            await YieldToWordAsync(cancellationToken);

            List<ParagraphRange> paragraphs = await Task.Run(
                () => BuildParagraphs(rawText, contentStart),
                cancellationToken);

            progress?.Report(14);
            cancellationToken.ThrowIfCancellationRequested();

            List<ProtectedTextRange> protectedRanges = await ProtectedRangeService.GetProtectedRangesAsync(
                doc,
                rawText,
                cancellationToken);
            var protectedIndex = new ProtectedRangeIndex(protectedRanges);

            string scannableText = await Task.Run(
                () => ProtectedRangeService.MaskProtectedText(rawText, protectedRanges, contentStart),
                cancellationToken);

            progress?.Report(30);
            await YieldToWordAsync(cancellationToken);

            FormattingIndex italics = await BuildFormattingIndexAsync(
                doc, contentStart, contentEnd, FormattingType.Italic, 30, 48, progress, cancellationToken);
            FormattingIndex subscripts = await BuildFormattingIndexAsync(
                doc, contentStart, contentEnd, FormattingType.Subscript, 48, 66, progress, cancellationToken);
            FormattingIndex superscripts = await BuildFormattingIndexAsync(
                doc, contentStart, contentEnd, FormattingType.Superscript, 66, 84, progress, cancellationToken);
            FormattingIndex omaths = await BuildOMathIndexAsync(
                doc, contentStart, progress, cancellationToken);

            progress?.Report(100);
            return new DocumentSnapshot
            {
                ContentStart = contentStart,
                ContentEnd = contentEnd,
                FullText = rawText,
                ScannableText = scannableText,
                Paragraphs = paragraphs,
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
                    string paragraphText = rawText.Substring(start, end - start);
                    
                    if (paragraphText.Length > 0)
                    {
                        paragraphs.Add(new ParagraphRange
                        {
                            Start = start,
                            End = start + paragraphText.Length,
                            Text = paragraphText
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

        private static async Task<FormattingIndex> BuildFormattingIndexAsync(
            Document doc,
            int contentStart,
            int contentEnd,
            FormattingType type,
            int progressStart,
            int progressEnd,
            IProgress<int> progress,
            CancellationToken cancellationToken)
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
            IProgress<int> progress,
            CancellationToken cancellationToken)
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
                        progress?.Report(84 + i * 15 / Math.Max(1, count));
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
            }

            index.SortAndMerge();
            progress?.Report(99);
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

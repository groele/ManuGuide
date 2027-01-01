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
        private enum FormattingType
        {
            Italic,
            Subscript,
            Superscript
        }

        // Local to one formatting operation. No Word objects, document-wide
        // guesses or answers for a neighboring (possibly protected) span.
        internal sealed class UniformSubscripts
        {
            private const int Capacity = 4096;
            private readonly Dictionary<(int Start, int End), int> answers =
                new Dictionary<(int, int), int>();

            internal bool HasCapacity => answers.Count < Capacity;

            internal void Record(int start, int end, int value)
            {
                if (HasCapacity && (value == 0 || value == -1 || value == 1))
                    answers[(start, end)] = value;
            }

            internal bool TryGet(int start, int end, out int value) =>
                answers.TryGetValue((start, end), out value);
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
            ICollection<string> warnings,
            WordScanTimings timing,
            IReadOnlyList<SnapshotTextSpan> probePartitions = null,
            UniformSubscripts uniform = null)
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
                void CheckBudget()
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (workMs + slice.ElapsedMilliseconds >= MaxFormatWorkMilliseconds)
                        throw new TimeoutException("格式检查已达时限，请分专项检查。");
                }
                async Task PauseAsync()
                {
                    workMs += slice.ElapsedMilliseconds;
                    await YieldToWordAsync(cancellationToken, timing);
                    slice.Restart();
                }
                var probe = probePartitions == null || spans.Count < 4 ? null :
                    new FormattingQueryPlan.UniformProbe(probePartitions, spans,
                        (left, right) =>
                        {
                            var target = doc.Range(contentStart + left, contentStart + right);
                            cancellationToken.ThrowIfCancellationRequested();
                            var font = target.Font;
                            cancellationToken.ThrowIfCancellationRequested();
                            return ReadFormattingValue(font, type);
                        });
                void ReportPosition(int completed)
                {
                    int percent = progressStart + (int)((long)completed * (progressEnd - progressStart) /
                        spans[spans.Count - 1].End);
                    if (percent > lastProgress) progress?.Report(lastProgress = percent);
                }

                for (int i = 0; i < spans.Count; i++)
                {
                    if (probe != null)
                    {
                        CheckBudget();
                        timing?.Mark(Step.Probe);
                        int next = probe.Resolve(i, index, cancellationToken);
                        timing?.Mark(Step.Other);
                        CheckBudget();
                        if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                            await PauseAsync();
                        if (next > i)
                        {
                            i = next - 1;
                            ReportPosition(spans[i].End);
                            continue;
                        }
                    }
                    var span = spans[i];
                    for (int chunkStart = contentStart + span.Start; chunkStart < contentStart + span.End; chunkStart += FormatChunkSize)
                    {
                        CheckBudget();
                        int chunkEnd = Math.Min(contentStart + span.End, chunkStart + FormatChunkSize);
                        Range range = null;
                        int chunkFormat;
                        if (type != FormattingType.Subscript || uniform == null ||
                            !uniform.TryGet(chunkStart, chunkEnd, out chunkFormat))
                        {
                            timing?.Mark(Step.Range);
                            range = doc.Range(chunkStart, chunkEnd);
                            cancellationToken.ThrowIfCancellationRequested();
                            timing?.Mark(Step.Font);
                            var font = range.Font;
                            cancellationToken.ThrowIfCancellationRequested();
                            timing?.Mark(Step.FontValue);
                            chunkFormat = ReadFormattingValue(font, type);
                            timing?.Mark(Step.Other);
                            CheckBudget();
                            if (type == FormattingType.Italic && uniform?.HasCapacity == true)
                            {
                                timing?.Mark(Step.PairedValue);
                                try { uniform.Record(chunkStart, chunkEnd, font.Subscript); }
                                catch (System.Runtime.InteropServices.COMException)
                                {
                                    // The later independent pass retries this exact range.
                                }
                                timing?.Mark(Step.Other);
                                CheckBudget();
                            }
                        }
                        if (chunkFormat == 1 || chunkFormat == -1)
                        {
                            index.AddRange(chunkStart - contentStart, chunkEnd - contentStart);
                        }
                        else if (chunkFormat != 0)
                        {
                            int cursor = chunkStart;
                            Find find = null;
                            try
                            {
                                while (cursor < chunkEnd)
                                {
                                    CheckBudget();
                                    if (runs >= MaxFindRunsPerFormat)
                                        throw new TimeoutException("格式过于密集，已达到检索上限。请分专项检查。");
                                    // A slow Font read or range reset may already have consumed this turn.
                                    // Word's shared Find options must be configured after any dispatcher yield.
                                    if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                                    {
                                        await PauseAsync();
                                        find = null;
                                    }
                                    if (find == null)
                                    {
                                        timing?.Mark(Step.FindSetup);
                                        find = ConfigureFormattingFind(range, type, cancellationToken);
                                        CheckBudget();
                                    }
                                    timing?.Mark(Step.FindExecute);
                                    bool found = find.Execute();
                                    timing?.Mark(Step.Other);
                                    CheckBudget();
                                    if (!found) break;
                                    timing?.Mark(Step.FindBounds);
                                    int start = range.Start;
                                    int end = range.End;
                                    timing?.Mark(Step.Other);
                                    CheckBudget();
                                    if (start >= chunkEnd) break;
                                    if (start < cursor || end <= start)
                                        throw new InvalidOperationException($"Word 查找未前进 ({cursor}, {start}–{end})。");
                                    end = Math.Min(end, chunkEnd);
                                    index.AddRange(start - contentStart, end - contentStart);
                                    runs++;
                                    cursor = end;
                                    if (cursor == chunkEnd) break;
                                    if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                                    {
                                        await PauseAsync();
                                        find = null;
                                    }
                                    timing?.Mark(Step.FindReset);
                                    range.SetRange(cursor, chunkEnd);
                                    timing?.Mark(Step.Other);
                                }
                            }
                            finally
                            {
                                if (find != null)
                                {
                                    try { find.ClearFormatting(); }
                                    catch { }
                                }
                            }
                        }

                        ReportPosition(chunkEnd - contentStart);
                        if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                            await PauseAsync();
                    }
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Debug.WriteLine($"Failed to build formatting index for {type}: " + ex.Message);
                warnings?.Add($"{type} 格式索引未完整建立：{ex.Message}");
            }

            index.SortAndMerge();
            return index;
        }

        private static int ReadFormattingValue(Font font, FormattingType type)
        {
            switch (type)
            {
                case FormattingType.Italic:
                    return font.Italic;
                case FormattingType.Subscript:
                    return font.Subscript;
                case FormattingType.Superscript:
                    return font.Superscript;
                default:
                    return 0;
            }
        }

        private static Find ConfigureFormattingFind(Range range, FormattingType type, CancellationToken token)
        {
            Find find = range.Find;
            token.ThrowIfCancellationRequested();
            find.ClearFormatting();
            token.ThrowIfCancellationRequested();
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

            token.ThrowIfCancellationRequested();
            find.Text = string.Empty;
            find.Forward = true;
            find.Format = true;
            find.Wrap = WdFindWrap.wdFindStop;
            find.MatchWildcards = false;
            return find;
        }
    }
}

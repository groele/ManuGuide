using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    // Pure managed code. Sparse documents need only a handful of exact Word font
    // queries. On dense manuscripts the existing bounded Find sweep is cheaper.
    internal sealed class FormattingQueryPlan
    {
        private readonly int limit;
        private readonly List<SnapshotTextSpan> italics = new List<SnapshotTextSpan>();
        private readonly List<SnapshotTextSpan> subscripts = new List<SnapshotTextSpan>();
        public bool FullIndex { get; private set; }
        public IReadOnlyList<SnapshotTextSpan> Italics => italics;
        public IReadOnlyList<SnapshotTextSpan> Subscripts => subscripts;

        private FormattingQueryPlan(int partitions)
        {
            limit = Math.Min(256, 32 + 4 * Math.Min(56, partitions));
        }

        public static FormattingQueryPlan Create(DocumentSnapshot source, string module, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var plan = new FormattingQueryPlan(source.ScannableRanges.Count);
            bool checkItalics = DiagnosticModuleRegistry.Includes(module, "ital");
            bool checkSubscripts = DiagnosticModuleRegistry.Includes(module, "sub");
            bool custom = DiagnosticModuleRegistry.Includes(module, "custom");
            using (DocumentScanContext.Begin(null, source, token))
            {
                try
                {
                    if (checkItalics) ItalicsScanner.PlanFormatting(source.FullText, plan);
                    token.ThrowIfCancellationRequested();
                    if (!plan.FullIndex && checkSubscripts)
                        SubscriptScanner.PlanFormatting(source.FullText, plan);
                    token.ThrowIfCancellationRequested();
                    if (!plan.FullIndex && custom)
                    {
                        // Use the scanner's matcher for both source and recommended phrases.
                        // A recommended phrase can contain up to 256 UTF-16 code units.
                        foreach (var span in JournalScanner.ItalicCandidates(source.FullText,
                            source.ScannableRanges, SettingsManager.Current, token))
                        {
                            token.ThrowIfCancellationRequested();
                            if (!plan.Add(plan.italics, span.Start, span.End - span.Start, 256)) break;
                        }
                    }
                    if (!checkItalics && !checkSubscripts && !custom) plan.RequireFullIndex();
                }
                catch (RegexMatchTimeoutException)
                {
                    // Never serve a partial candidate set as a complete index.
                    plan.RequireFullIndex();
                }
            }
            token.ThrowIfCancellationRequested();
            if (!plan.FullIndex)
            {
                Merge(plan.italics);
                Merge(plan.subscripts);
            }
            return plan;
        }

        public void RequireFullIndex() => FullIndex = true;
        public bool AddItalic(int start, int length) => Add(italics, start, length);
        public bool AddSubscript(int start, int length) => Add(subscripts, start, length);

        private bool Add(List<SnapshotTextSpan> spans, int start, int length, int maxLength = 128)
        {
            // Adjacent digits and overlapping journal rules need only one font query.
            // Account for the merged range before applying the COM budget.
            if (spans.Count > 0)
            {
                var previous = spans[spans.Count - 1];
                if (previous.Start <= start && start <= previous.End && start + length - previous.Start <= maxLength)
                {
                    previous.End = Math.Max(previous.End, start + length);
                    return true;
                }
            }
            if (italics.Count + subscripts.Count >= limit || length > maxLength)
            {
                RequireFullIndex();
                return false;
            }
            spans.Add(new SnapshotTextSpan { Start = start, End = start + length });
            return true;
        }

        // The exact candidate list remains unchanged. A uniform Font answer over
        // several nearby ranges also answers each constituent query. Mixed values
        // fall back to the original per-range implementation, including Word Find.
        internal sealed class UniformProbe
        {
            private const int MinQueries = 4;
            private const int MaxWidth = 128;
            private readonly IReadOnlyList<SnapshotTextSpan> allowed;
            private readonly IReadOnlyList<SnapshotTextSpan> queries;
            private readonly Func<int, int, int> read;
            private int partition, nextProbe, misses;

            internal UniformProbe(IReadOnlyList<SnapshotTextSpan> allowed,
                IReadOnlyList<SnapshotTextSpan> queries, Func<int, int, int> read)
            {
                this.allowed = allowed;
                this.queries = queries;
                this.read = read;
            }

            // Input and output are indices into the original sorted, disjoint
            // candidate list. Return first unchanged to request exact retrieval.
            internal int Resolve(int first, FormattingIndex result, CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                if (misses >= 2 || first < nextProbe || queries.Count - first < MinQueries) return first;
                int start = queries[first].Start;
                while (partition < allowed.Count && allowed[partition].End <= start)
                {
                    if ((partition & 255) == 0) token.ThrowIfCancellationRequested();
                    partition++;
                }
                if (partition >= allowed.Count || start < allowed[partition].Start) return first;
                int boundary = allowed[partition].End;
                int after = first;
                while (after < queries.Count && queries[after].End <= boundary &&
                       queries[after].End - start <= MaxWidth) after++;
                nextProbe = after;
                if (after - first < MinQueries) return first;

                int value;
                try { value = read(start, queries[after - 1].End); }
                catch (System.Runtime.InteropServices.COMException)
                {
                    token.ThrowIfCancellationRequested();
                    // A broad probe is optional. Errors on an exact query are
                    // still handled by the standard incomplete-index path.
                    misses++;
                    return first;
                }
                token.ThrowIfCancellationRequested();
                if (value != 0 && value != -1 && value != 1)
                {
                    misses++;
                    return first;
                }
                if (value != 0)
                    for (int i = first; i < after; i++)
                        result.AddRange(queries[i].Start, queries[i].End);
                return after;
            }
        }

        private static void Merge(List<SnapshotTextSpan> spans)
        {
            spans.Sort((a, b) => a.Start.CompareTo(b.Start));
            int used = 0;
            for (int i = 0; i < spans.Count; i++)
            {
                var current = spans[i];
                if (used == 0 || current.Start > spans[used - 1].End)
                    spans[used++] = current;
                else
                    spans[used - 1].End = Math.Max(spans[used - 1].End, current.End);
            }
            spans.RemoveRange(used, spans.Count - used);
        }
    }
}

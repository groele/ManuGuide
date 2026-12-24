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
            var plan = new FormattingQueryPlan(source.ScannableRanges.Count);
            bool all = module == "all";
            using (DocumentScanContext.Begin(null, source, token))
            {
                try
                {
                    if (all || module == "ital") ItalicsScanner.PlanFormatting(source.FullText, plan);
                    if (!plan.FullIndex && (all || module == "sub"))
                        SubscriptScanner.PlanFormatting(source.FullText, plan);
                    if (!all && module != "ital" && module != "sub") plan.RequireFullIndex();
                }
                catch (RegexMatchTimeoutException)
                {
                    // Never serve a partial candidate set as a complete index.
                    plan.RequireFullIndex();
                }
            }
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

        private bool Add(List<SnapshotTextSpan> spans, int start, int length)
        {
            // Adjacent digits in one formula need only one font query.
            // Account for the merged range before applying the COM budget.
            if (spans.Count > 0)
            {
                var previous = spans[spans.Count - 1];
                if (previous.End == start && start + length - previous.Start <= 128)
                {
                    previous.End += length;
                    return true;
                }
            }
            if (italics.Count + subscripts.Count >= limit || length > 128)
            {
                RequireFullIndex();
                return false;
            }
            spans.Add(new SnapshotTextSpan { Start = start, End = start + length });
            return true;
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

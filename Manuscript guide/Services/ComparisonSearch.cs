using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal sealed class ComparisonSearch
    {
        // A long paragraph can contain millions of matches. Keep one offset per 128 hits,
        // so navigation scans at most 127 further occurrences within the same paragraph.
        private struct Anchor
        {
            internal ComparisonRow Row;
            internal bool Left;
            internal int Index, Offset;
        }
        private readonly List<Anchor> anchors = new List<Anchor>();
        private readonly string query;
        internal int Count { get; private set; }

        internal ComparisonSearch(IReadOnlyList<ComparisonRow> rows, string needle, bool reversed, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            query = needle;
            if (string.IsNullOrEmpty(query)) return;
            foreach (var row in rows)
            {
                token.ThrowIfCancellationRequested();
                Read(row, !reversed, token);
                Read(row, reversed, token);
            }
        }

        private void Read(ComparisonRow row, bool left, CancellationToken token)
        {
            string value = left ? row.Left : row.Right;
            if (string.IsNullOrEmpty(value)) return;
            int start = 0, n = 0;
            while (start <= value.Length - query.Length)
            {
                // Overlap windows by the length of the query so that a match crossing
                // a boundary is counted exactly once. No regex or culture-specific collation.
                int next = Math.Min(value.Length, start + 16384);
                int stop = Math.Min(value.Length, next + query.Length - 1);
                int hit = value.IndexOf(query, start, stop - start, StringComparison.OrdinalIgnoreCase);
                if (hit < 0) { token.ThrowIfCancellationRequested(); start = next; continue; }
                if ((n++ & 127) == 0)
                {
                    token.ThrowIfCancellationRequested();
                    anchors.Add(new Anchor { Row = row, Left = left, Index = Count, Offset = hit });
                }
                Count++;
                start = hit + query.Length;
            }
        }

        private int AnchorFor(int index)
        {
            int lo = 0, hi = anchors.Count;
            while (lo + 1 < hi)
            {
                int mid = (lo + hi) / 2;
                if (anchors[mid].Index > index) hi = mid; else lo = mid;
            }
            return lo;
        }

        internal ComparisonHit At(int index)
        {
            if (index < 0 || index >= Count) throw new ArgumentOutOfRangeException(nameof(index));
            var anchor = anchors[AnchorFor(index)];
            var value = anchor.Left ? anchor.Row.Left : anchor.Row.Right;
            int offset = anchor.Offset;
            for (int i = anchor.Index; i < index; i++)
                offset = value.IndexOf(query, offset + query.Length, StringComparison.OrdinalIgnoreCase);
            return new ComparisonHit { Row = anchor.Row, Left = anchor.Left, Start = offset, End = offset + query.Length };
        }

        // Re-find the very same occurrence after toggling "changes only" or swapping panes.
        internal int Locate(ComparisonHit prior)
        {
            if (prior == null) return -1;
            int found = -1;
            foreach (var anchor in anchors)
            {
                if (anchor.Row == prior.Row && anchor.Left == prior.Left && anchor.Offset <= prior.Start) found = anchor.Index;
                else if (found >= 0) break;
            }
            if (found < 0) return -1;
            var value = prior.Left ? prior.Row.Left : prior.Row.Right;
            int offset = anchors[AnchorFor(found)].Offset;
            while (offset < prior.Start)
            {
                offset = value.IndexOf(query, offset + query.Length, StringComparison.OrdinalIgnoreCase);
                if (offset < 0) return -1;
                found++;
            }
            return offset == prior.Start ? found : -1;
        }
    }
}

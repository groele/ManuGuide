using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal sealed class ManuscriptComparison
    {
        internal string Summary { get; set; }
        internal DocumentFormatComparison Layout { get; set; } = new DocumentFormatComparison();
        internal IReadOnlyList<ComparisonRow> Rows { get; }
        internal IReadOnlyList<ComparisonRow> Changes { get; }
        internal int IndexOf(ComparisonRow row) => row.Position;
        internal bool Complete { get; }
        internal int SearchVolume { get; }
        internal ManuscriptComparison(string summary, List<ComparisonRow> rows = null)
        {
            Summary = summary;
            Complete = rows != null;
            Rows = rows ?? new List<ComparisonRow>();
            foreach (var row in Rows) SearchVolume += 2 + (row.Left?.Length ?? 0) + (row.Right?.Length ?? 0);
            Changes = Rows.Where(r => r.Changed).ToArray();
            for (int i = 0; i < Changes.Count; i++) Changes[i].Position = i;
        }
    }

    // Matches use source-side coordinates. Swapping the two panes only changes reading order.
    internal sealed class ComparisonHit
    {
        internal ComparisonRow Row;
        internal bool Left;
        internal int Start, End;
    }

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

    // The two cells always move together, including empty and one-sided paragraphs.
    internal sealed class ComparisonRow
    {
        internal readonly string Left, Right;
        internal readonly int LeftNumber, RightNumber;
        internal int Position { get; set; }
        internal bool Changed => Left != Right;
        internal ComparisonRow(int leftNumber, string left, int rightNumber, string right)
        { LeftNumber = leftNumber; Left = left; RightNumber = rightNumber; Right = right; }

        internal struct Span
        {
            internal int Start, End;
            internal Span(int start, int end) { Start = start; End = end; }
        }

        // Compute inline highlights only for realized rows. Align Unicode text elements
        // rather than UTF-16 code units so paired surrogates and accents stay intact.
        internal void Highlights(out List<Span> left, out List<Span> right)
        {
            left = new List<Span>();
            right = new List<Span>();
            if (!Changed || Left == null || Right == null) return;
            int prefix = 0, endA = Left.Length, endB = Right.Length;
            while (prefix < endA && prefix < endB && Left[prefix] == Right[prefix]) prefix++;
            while (prefix > 0 && (Continues(Left, prefix) || Continues(Right, prefix))) prefix--;
            while (endA > prefix && endB > prefix && Left[endA-1] == Right[endB-1]) { endA--; endB--; }
            while (endA < Left.Length && (Continues(Left, endA) || Continues(Right, endB))) { endA++; endB++; }
            // Keep the same numeric measurement together, including its decimal point.
            while (prefix > 0 && (InsideNumber(Left, prefix) || InsideNumber(Right, prefix))) prefix--;
            while (endA < Left.Length && (InsideNumber(Left, endA) || InsideNumber(Right, endB))) { endA++; endB++; }
            if ((long)(endA - prefix) * (endB - prefix) > 160000 || endA - prefix > 2048 || endB - prefix > 2048)
            {
                // Preserve the full paragraph, bounding the work for a long rewrite.
                if (prefix < endA) left.Add(new Span(prefix, endA));
                if (prefix < endB) right.Add(new Span(prefix, endB));
                return;
            }
            int[] a = Boundaries(Left, prefix, endA), b = Boundaries(Right, prefix, endB);
            bool Same(int i, int j) => a[i + 1] - a[i] == b[j + 1] - b[j] &&
                string.CompareOrdinal(Left, a[i], Right, b[j], a[i + 1] - a[i]) == 0;
            var lcs = new ushort[a.Length, b.Length];
            for (int i = a.Length - 2; i >= 0; i--)
                for (int j = b.Length - 2; j >= 0; j--)
                    lcs[i, j] = Same(i, j) ? (ushort)(1 + lcs[i+1, j+1]) : Math.Max(lcs[i+1, j], lcs[i, j+1]);
            int x = 0, y = 0;
            while (x + 1 < a.Length || y + 1 < b.Length)
            {
                if (x+1 < a.Length && y+1 < b.Length && Same(x, y)) { x++; y++; }
                else if (y+1 == b.Length || x+1 < a.Length && lcs[x+1, y] >= lcs[x, y+1])
                {
                    Add(left, a[x], a[x+1]);
                    if (InsideNumber(Right, b[y])) Add(right, b[y], b[y]);
                    x++;
                }
                else
                {
                    Add(right, b[y], b[y+1]);
                    if (InsideNumber(Left, a[x])) Add(left, a[x], a[x]);
                    y++;
                }
            }
            left = Measurements(Left, left);
            right = Measurements(Right, right);
        }

        private static bool Numeric(string s, int i) => i >= 0 && i < s.Length &&
            (char.IsDigit(s[i]) || (s[i] == '.' || s[i] == ',') && i > 0 && i+1 < s.Length &&
                char.IsDigit(s[i-1]) && char.IsDigit(s[i+1]));
        private static bool InsideNumber(string s, int i) => Numeric(s, i-1) && Numeric(s, i);

        private static List<Span> Measurements(string text, List<Span> differences)
        {
            var result = new List<Span>();
            foreach (var diff in differences)
            {
                int start = diff.Start, end = diff.End;
                if (result.Count > 0 && end <= result[result.Count-1].End) continue;
                while (InsideNumber(text, start)) start--;
                while (InsideNumber(text, end)) end++;
                int last = result.Count-1;
                if (last >= 0 && start <= result[last].End)
                    result[last] = new Span(result[last].Start, end);
                else if (start < end) result.Add(new Span(start, end));
            }
            return result;
        }

        private static bool Continues(string s, int index)
        {
            if (index == s.Length) return false;
            if (char.IsLowSurrogate(s[index])) return true;
            var kind = CharUnicodeInfo.GetUnicodeCategory(s, index);
            return kind == UnicodeCategory.NonSpacingMark || kind == UnicodeCategory.EnclosingMark ||
                kind == UnicodeCategory.SpacingCombiningMark;
        }

        private static int[] Boundaries(string s, int start, int end)
        {
            var result = StringInfo.ParseCombiningCharacters(s.Substring(start, end-start));
            for (int i = 0; i < result.Length; i++) result[i] += start;
            Array.Resize(ref result, result.Length + 1);
            result[result.Length-1] = end;
            return result;
        }

        private static void Add(List<Span> spans, int start, int end)
        {
            int last = spans.Count - 1;
            if (last >= 0 && spans[last].End == start) spans[last] = new Span(spans[last].Start, end);
            else spans.Add(new Span(start, end));
        }
    }
}

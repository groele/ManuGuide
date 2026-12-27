using System;
using System.Text;
using System.Threading;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // An isolated undo has no trusted snapshot. Re-read the story in a bounded
    // number of Word calls. Projected offsets are only used to compare ordering
    // with section headings. They must never be used to construct a Word Range.
    internal static class LiveTargetProtection
    {
        internal static bool TryCheck(Word.Document doc, int start, string expected, out bool blocked)
        {
            blocked = true;
            var body = doc.Content;
            int origin = body.Start, limit = body.End, end = start + expected.Length;
            if (start < origin || end > limit || end <= start) return false;
            int count = doc.Fields.Count;
            string text;
            int targetEnd;
            if (count == 0)
            {
                text = (body.Text ?? "").Replace("\r\a", "\r");
                targetEnd = end - origin;
                if (text.Length != limit - origin ||
                    string.CompareOrdinal(text, start - origin, expected, 0, expected.Length) != 0) return false;
            }
            else
            {
                var left = doc.Range(origin, start);
                var right = doc.Range(end, limit);
                if (left.Fields.Count + right.Fields.Count != count) return false;
                string whole = WithCodes(body);
                if (!TryProject(whole, WithCodes(left), expected, WithCodes(right), count, out text, out targetEnd))
                    return false;
            }

            // Collapsing fields may change the length limit of inline LaTeX.
            // A possible delimiter requires the full position-preserving pass.
            if (ProtectedRangeService.IsFormulaProtectionEnabled() && ProtectedRangeService.MayContainLatex(text))
                return false;
            blocked = IsReferenceTarget(text, targetEnd);
            return true;
        }

        internal static bool IsReferenceTarget(string text, int targetEnd)
        {
            if (!ProtectedRangeService.IsReferenceProtectionEnabled()) return false;
            var heading = ProtectedRangeService.FindReferencesSectionInText(text, 0, CancellationToken.None);
            return heading != null && targetEnd > heading.Start;
        }

        private static string WithCodes(Word.Range range)
        {
            // The retrieval flag belongs to this temporary range, never the active window.
            range.TextRetrievalMode.IncludeFieldCodes = true;
            return range.Text ?? string.Empty;
        }

        internal static bool TryProject(string whole, string left, string target, string right, int fields,
            out string text, out int targetEnd)
        {
            text = null;
            targetEnd = -1;
            if (target.Length == 0 || fields < 1 || whole.Length != (long)left.Length + target.Length + right.Length ||
                !whole.StartsWith(left, StringComparison.Ordinal) || !whole.EndsWith(right, StringComparison.Ordinal) ||
                string.CompareOrdinal(whole, left.Length, target, 0, target.Length) != 0) return false;

            // A field replaces a nonempty run of the same sentinel used by
            // the full protection index. Keep every paragraph boundary outside it.
            int cursor = 0, seen = 0;
            var result = new StringBuilder(Math.Min(whole.Length, 32768));
            while (cursor < whole.Length)
            {
                char ch = whole[cursor];
                if (ch == '\u0013')
                {
                    int first = cursor++;
                    while (cursor < whole.Length && whole[cursor] != '\u0015')
                    {
                        if (whole[cursor] == '\u0013' || whole[cursor] == '\u0014') return false;
                        cursor++;
                    }
                    if (cursor == whole.Length || cursor == first + 1) return false;
                    cursor++;
                    if (first < left.Length + target.Length && cursor > left.Length) return false;
                    seen++;
                    result.Append('\u0001');
                }
                else
                {
                    if (ch == '\u0014' || ch == '\u0015') return false;
                    cursor++;
                    if (ch != '\a' || cursor < 2 || whole[cursor - 2] != '\r') result.Append(ch);
                }
                if (cursor == left.Length + target.Length) targetEnd = result.Length;
            }
            if (seen != fields || targetEnd < target.Length) return false;
            text = result.ToString();
            return true;
        }
    }
}

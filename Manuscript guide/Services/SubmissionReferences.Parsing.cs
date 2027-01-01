using System;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal static partial class SubmissionReferences
    {
        private sealed class Numbers
        {
            private readonly StringBuilder sample = new StringBuilder();
            internal int Count;
            internal void Add(int n)
            {
                if (++Count <= 6) { if (Count > 1) sample.Append("、"); sample.Append(n); }
            }
            public override string ToString() => Count <= 6 ? sample.ToString() : sample + $" 等 {Count} 个";
        }

        // Difference array: even a dense manuscript with many repeated ranges
        // requires just two increments per range. A malformed group commits nothing.
        private sealed class Citations
        {
            internal readonly int[] Delta = new int[MaxNumber + 2];
            private readonly int[] pairs = new int[MaxGroup];
            internal int Groups, Max;
            internal int MissingAt = -1, MissingEnd;
            internal bool Uncertain;

            internal void Read(string s, int start, int end, int first, int[] present, CancellationToken token)
            {
                int last = present.Length - 1;
                for (int p = first; p < end;)
                {
                    token.ThrowIfCancellationRequested();
                    int width = Math.Min(4096, end - p);
                    int at = p == first ? first : s.IndexOfAny(Openers, p, width);
                    if (at < 0) { p += width; continue; }
                    // Skip runs of markup without repeating an IndexOfAny search per bracket.
                    int outer = at;
                    while (at + 1 < end && s[at + 1] == s[at])
                    {
                        if ((++at & 4095) == 0) token.ThrowIfCancellationRequested();
                    }
                    p = at + 1;
                    int limit = p + Math.Min(end - p, MaxGroup);
                    Skip(s, ref p, limit);
                    if (p == limit || !Digit(s[p])) continue;
                    char close = Closing(s[at]);
                    int count = 0;
                    bool complete = false;
                    while (p < limit && count + 2 <= pairs.Length)
                    {
                        int lo = Number(s, ref p, limit);
                        if (lo == 0) break;
                        Skip(s, ref p, limit);
                        int hi = lo;
                        if (p < limit && Dash(s[p]))
                        {
                            ++p;
                            Skip(s, ref p, limit);
                            hi = Number(s, ref p, limit);
                            if (hi <= lo || hi - lo >= MaxRange) break;
                            Skip(s, ref p, limit);
                        }
                        if (p >= limit || (hi > last && (Year(hi) || hi > last + 100))) break;
                        pairs[count++] = lo;
                        pairs[count++] = hi;
                        if (s[p] == close) { ++p; complete = true; break; }
                        if (",，、;；".IndexOf(s[p]) < 0) break;
                        ++p;
                        Skip(s, ref p, limit);
                    }
                    if (!complete || outer != at || Ambiguous(s, at, p, start, end, token))
                    {
                        Uncertain = true;
                        continue;
                    }
                    ++Groups;
                    for (int i = 0; i < count; i += 2)
                    {
                        int lo = pairs[i], hi = pairs[i + 1];
                        if (MissingAt < 0 && (hi > last || present[hi] - present[lo - 1] != hi - lo + 1))
                        {
                            MissingAt = at;
                            MissingEnd = p;
                        }
                        ++Delta[lo];
                        --Delta[hi + 1];
                        Max = Math.Max(Max, hi);
                    }
                }
            }
        }

        private static bool Ambiguous(string s, int at, int after, int start, int end, CancellationToken token)
        {
            int left = at - 1;
            while (left >= start && Space(s[left]))
                if ((--left & 4095) == 0) token.ThrowIfCancellationRequested();
            Skip(s, ref after, end, token);
            if (left >= start && (Dash(s[left]) || "=+*/<>≤≥".IndexOf(s[left]) >= 0)) return true;
            if (after < end && (Dash(s[after]) || "=+*/<>≤≥".IndexOf(s[after]) >= 0)) return true;
            if (left >= start && s[left] == '.') --left;
            if (left < start) return false;
            char last = s[left];
            if (last >= 'A' && last <= 'Z') last = (char)(last + ('a' - 'A'));
            foreach (string prefix in NonCitation)
            {
                if (last < 128 && prefix[prefix.Length - 1] != last) continue;
                int pos = left + 1 - prefix.Length;
                if (pos < start || (prefix[0] < 128 && pos > start && char.IsLetter(s[pos - 1]))) continue;
                if (string.Compare(s, pos, prefix, 0, prefix.Length, StringComparison.OrdinalIgnoreCase) == 0) return true;
            }
            return left == at - 1 && left >= start && s[left] < 128 && char.IsLetter(s[left]) &&
                (left == start || !char.IsLetter(s[left - 1]));
        }

        private static int Entry(string s, int p, int end, CancellationToken token)
        {
            char close = Closing(s[p]);
            if (close != '\0') { ++p; Skip(s, ref p, end, token); }
            int value = Number(s, ref p, end);
            if (value == 0) return 0;
            if (close != '\0') Skip(s, ref p, end, token);
            if (p == end || (close != '\0' ? s[p] != close : ".．)）".IndexOf(s[p]) < 0)) return 0;
            if (close == '\0' && p + 1 < end && Digit(s[p + 1])) return 0;
            ++p;
            Skip(s, ref p, end, token);
            return p < end ? value : 0;
        }

        private static int Number(string s, ref int p, int end)
        {
            if (p == end || s[p] == '0') return 0;
            int n = 0;
            while (p < end && Digit(s[p]))
            {
                n = n * 10 + s[p++] - '0';
                if (n > MaxNumber) return 0;
            }
            return n;
        }

        private readonly struct BodyLine
        {
            internal readonly int Start, End, Open;
            internal BodyLine(int start, int end, int open) { Start = start; End = end; Open = open; }
        }

        // Collect line boundaries, field hints and the first possible citation
        // together. A field AFTER a bracket still disqualifies the whole line.
        private static int ScanLine(string s, int start, int end, CancellationToken token,
            out int mark, out int open, out bool field)
        {
            mark = open = -1;
            bool hint = false;
            int p = start;
            while (p < end)
            {
                int stop = p + Math.Min(4096, end - p);
                for (; p < stop; ++p)
                {
                    char c = s[p];
                    if (c < 32)
                    {
                        if (c >= '\n' && c <= '\r') goto Finished;
                        if (c >= '\u0013' && c <= '\u0015' && mark < 0) mark = p;
                    }
                    else if (c == '[' || c == '［' || c == '【') { if (open < 0) open = p; }
                    else if (c == '\u2028' || c == '\u2029') goto Finished;
                    else if (c == '_' || ((c == 'D' || c == 'd') && p > start && (s[p - 1] == 'D' || s[p - 1] == 'd'))) hint = true;
                }
                if (p < end) token.ThrowIfCancellationRequested();
            }
        Finished:
            field = mark >= 0 || (hint && Field(s, start, p, token));
            return p;
        }

        private static int LineEnd(string s, int p, int end)
        {
            int i = s.IndexOfAny(Breaks, p, end - p);
            return i < 0 ? end : i;
        }

        private static bool Field(string s, int p, int end, CancellationToken token)
        {
            // One pass over this paragraph. Check each ADDIN token independently:
            // "paddingADDIN ..." must not mask a valid tag later in the same line.
            for (int i = p; i < end; ++i)
            {
                if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                char c = s[i];
                if (c >= '\u0013' && c <= '\u0015') return true;
                if (c == '_')
                {
                    if (i - p >= 3 && (HasToken(s, i - 3, end, "CSL_CITATION") ||
                        HasToken(s, i - 3, end, "CSL_BIBLIOGRAPHY"))) return true;
                }
                else if ((c == 'D' || c == 'd') && i > p && end - i >= 5 &&
                    (s[i + 1] == 'D' || s[i + 1] == 'd') && HasToken(s, i - 1, end, "ADDIN ") &&
                    (i == p + 1 || !char.IsLetterOrDigit(s[i - 2]))) return true;
            }
            return false;
        }

        private static bool Is(string s, string[] choices, bool prefix)
        {
            foreach (string value in choices)
            {
                if (s.Equals(value, StringComparison.OrdinalIgnoreCase)) return true;
                if (!prefix || s.Length <= value.Length || !s.StartsWith(value, StringComparison.OrdinalIgnoreCase)) continue;
                int i = value.Length;
                if (s[i] == ':' || s[i] == '：') return true;
                if (!Space(s[i]) && value != "附录") continue;
                Skip(s, ref i, s.Length);
                int label = i;
                while (i < s.Length && (Digit(s[i]) || (s[i] >= 'A' && s[i] <= 'Z') ||
                    (value == "附录" && "一二三四五六七八九十".IndexOf(s[i]) >= 0))) ++i;
                if (i == label || i - label > 3) continue;
                Skip(s, ref i, s.Length);
                if (i == s.Length || ".:：、-–—".IndexOf(s[i]) >= 0) return true;
            }
            return false;
        }

        private static string CitationTarget(string s, int at, int end, CancellationToken token)
        {
            if (at < 0 || end <= at || end - at > 100) return null;
            for (int i = at; i < end; ++i)
                if (char.IsControl(s[i]) || char.IsSurrogate(s[i])) return null;
            string exact = Unique(s, at, end, token);
            if (exact != null) return exact;
            int pad = Math.Min(16, (100 - (end - at)) / 2);
            int left = at, right = end;
            while (left > 0 && at - left < pad && Inline(s[left - 1])) --left;
            while (right < s.Length && right - end < pad && Inline(s[right])) ++right;
            Trim(s, ref left, ref right);
            return Unique(s, left, right, token);
        }

        private static string Target(string s, int at, CancellationToken token)
        {
            if (at < 0) return null;
            int end = LineEnd(s, at, at + Math.Min(80, s.Length - at));
            // Word often inserts a tab after the entry number. Use a unique
            // fragment of the title rather than passing controls to Word Find.
            int tab = s.IndexOf('\t', at, end - at);
            if (tab >= 0 && tab - at < 12) { at = tab + 1; Skip(s, ref at, end); }
            int stop = at;
            while (stop < end && Inline(s[stop])) ++stop;
            return stop - at >= 4 ? Unique(s, at, stop, token) : null;
        }

        private static string Unique(string s, int at, int end, CancellationToken token)
        {
            string fragment = s.Substring(at, end - at).TrimEnd();
            if (fragment.Length == 0) return null;
            // The candidate itself is the known match at "at". Inspect every
            // other possible start, including overlaps crossing chunk edges.
            int last = s.Length - fragment.Length;
            for (int p = 0; p <= last;)
            {
                token.ThrowIfCancellationRequested();
                if (p == at) { ++p; continue; }
                int count = Math.Min(16384, (p < at ? at : last + 1) - p);
                if (s.IndexOf(fragment, p, count + fragment.Length - 1, StringComparison.Ordinal) >= 0)
                    return null;
                p += count;
            }
            return fragment;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Threading;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    // Pure managed search. Matches use offsets in FullText; the caller alone
    // validates the live document and applies the bounded set of Word markers.
    internal static class KeywordSearch
    {
        internal const int MaxTermLength = 256;
        internal const int MaxTerms = 2000;
        internal const int MaxMarkers = 300;
        internal const int MaxTextMatches = 20000;
        internal const int MaxCandidates = 100000;

        internal sealed class Result
        {
            internal int TotalCount;
            internal bool WasTruncated, TermsWereTruncated;
            internal readonly List<MultiPatternTextMatch> MatchesToMark = new List<MultiPatternTextMatch>();
            internal readonly Dictionary<string, int> FoundByTerm = new Dictionary<string, int>(StringComparer.Ordinal);
        }

        internal static string[] ParseTerms(string input, out bool wasTruncated)
        {
            wasTruncated = false;
            if (string.IsNullOrEmpty(input)) return Array.Empty<string>();
            var terms = new List<string>(64);
            int first = -1, end = 0;
            for (int i = 0; i <= input.Length; ++i)
            {
                if (i != input.Length && !Separator(input[i]))
                {
                    // Track trimmed bounds before allocating. Pasting a very long
                    // invalid term must not allocate another copy on the UI thread.
                    if (!char.IsWhiteSpace(input[i]))
                    {
                        if (first < 0) first = i;
                        end = i + 1;
                    }
                    continue;
                }
                if (first < 0) continue;
                if (end - first > MaxTermLength) wasTruncated = true;
                else if (terms.Count == MaxTerms) { wasTruncated = true; break; }
                else terms.Add(input.Substring(first, end - first));
                first = -1;
            }
            return terms.ToArray();
        }

        private static bool Separator(char c) =>
            c == ',' || c == '，' || c == ';' || c == '；' || c == '\r' || c == '\n';

        private static bool WordChar(char c) => char.IsLetterOrDigit(c) || c == '_' || c == '-';

        internal static Result Find(DocumentSnapshot snapshot, string[] terms, bool termsWereTruncated,
            bool caseSensitive, bool wholeWord, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            if (!snapshot.IsComplete || snapshot.FullText == null || snapshot.ScannableRanges == null ||
                snapshot.ProtectedRanges == null || (snapshot.Features & SnapshotFeatures.ProtectedRanges) == 0)
                throw new InvalidOperationException("未能确认正文保护区，请重新查找。");

            var result = new Result { TermsWereTruncated = termsWereTruncated };
            string text = snapshot.FullText;
            var spans = snapshot.ScannableRanges;
            if (terms == null || terms.Length == 0 || text.Length == 0 || spans.Count == 0) return result;

            int accepted = 0;
            IEnumerable<string> CheckedTerms()
            {
                foreach (string raw in terms)
                {
                    token.ThrowIfCancellationRequested();
                    string term = raw?.Trim();
                    if (string.IsNullOrEmpty(term)) continue;
                    if (term.Length > MaxTermLength) { result.TermsWereTruncated = true; continue; }
                    if (accepted == MaxTerms) { result.TermsWereTruncated = true; yield break; }
                    accepted++;
                    yield return term;
                }
            }

            var matcher = MultiPatternTextMatcher.Build(CheckedTerms(), caseSensitive, token);
            token.ThrowIfCancellationRequested();
            if (accepted == 0) return result;
            int candidates = 0, previousEnd = 0;
            for (int index = 0; index < spans.Count; ++index)
            {
                token.ThrowIfCancellationRequested();
                var span = spans[index];
                if (span == null || span.Start < previousEnd || span.End < span.Start || span.End > text.Length ||
                    snapshot.ProtectedRanges.Intersects(checked(snapshot.ContentStart + span.Start),
                        checked(snapshot.ContentStart + span.End)))
                    throw new InvalidOperationException("正文与保护区范围不一致，请重新查找。");
                int first = span.Start, end = span.End;
                previousEnd = end;
                foreach (var hit in matcher.FindInRange(text, first, end, token))
                {
                    if ((candidates & 255) == 0) token.ThrowIfCancellationRequested();
                    if (++candidates > MaxCandidates) { result.WasTruncated = true; return result; }
                    int start = hit.Start, stop = start + hit.Length;
                    if (wholeWord && ((start > first && WordChar(text[start - 1])) ||
                        (stop < end && WordChar(text[stop])))) continue;
                    result.FoundByTerm.TryGetValue(hit.Term, out int count);
                    result.FoundByTerm[hit.Term] = count + 1;
                    if (result.MatchesToMark.Count < MaxMarkers) result.MatchesToMark.Add(hit);
                    if (++result.TotalCount >= MaxTextMatches) { result.WasTruncated = true; return result; }
                }
            }
            token.ThrowIfCancellationRequested();
            return result;
        }
    }
}

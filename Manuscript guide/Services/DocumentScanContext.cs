using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    public sealed class DocumentScanContext : IDisposable
    {
        private static readonly System.Threading.AsyncLocal<DocumentScanContext> currentLocal = new System.Threading.AsyncLocal<DocumentScanContext>();
        private readonly object statsLock = new object();
        private readonly object issueBudgetLock = new object();
        private readonly Dictionary<string, int> issueCountsByModule = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, int> issueCountsByRule = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<IssueReservationKey> reservedIssues = new HashSet<IssueReservationKey>();
        private const int MaxIssuesPerRule = 500;
        private const int MaxIssuesPerModule = 2000;
        private const int MaxIssuesPerScan = 5000;
        private int acceptedIssueCount;
        private int suppressedIssueCount;

        private readonly DocumentScanContext previous;

        private DocumentScanContext(Document doc)
        {
            Document = doc;
            ContentStart = GetContentStart(doc);
            RawText = doc == null ? string.Empty : doc.Content.Text;
            ProtectedRanges = ProtectedRangeService.GetProtectedRanges(doc, RawText);
            RuleStats = new Dictionary<string, ScannerRuleStats>();
            TextSegments = BuildTextSegments(doc, RawText);
            previous = currentLocal.Value;
            currentLocal.Value = this;
        }

        private DocumentScanContext(Document doc, DocumentSnapshot snapshot)
        {
            Document = doc;
            Snapshot = snapshot;
            ContentStart = snapshot.ContentStart;
            RawText = snapshot.FullText;
            ProtectedRanges = new List<ProtectedTextRange>(snapshot.ProtectedRanges.Ranges);
            RuleStats = new Dictionary<string, ScannerRuleStats>();
            
            TextSegments = new List<TextSegment>();
            foreach (var p in snapshot.Paragraphs)
            {
                TextSegments.Add(new TextSegment
                {
                    TextStart = p.Start,
                    TextEnd = p.End,
                    DocumentStart = p.Start + ContentStart,
                    DocumentEnd = p.End + ContentStart
                });
            }

            previous = currentLocal.Value;
            currentLocal.Value = this;
        }

        public Document Document { get; private set; }
        public DocumentSnapshot Snapshot { get; private set; }
        public int ContentStart { get; private set; }
        public string RawText { get; private set; }
        public List<ProtectedTextRange> ProtectedRanges { get; private set; }
        public Dictionary<string, ScannerRuleStats> RuleStats { get; private set; }
        private List<TextSegment> TextSegments { get; set; }

        public static DocumentScanContext Current
        {
            get { return currentLocal.Value; }
        }

        public static DocumentScanContext Begin(Document doc)
        {
            return new DocumentScanContext(doc);
        }

        public static DocumentScanContext Begin(Document doc, DocumentSnapshot snapshot)
        {
            return new DocumentScanContext(doc, snapshot);
        }

        public static string GetText(Document doc)
        {
            var current = currentLocal.Value;
            // Scanners now receive the immutable original text and use the
            // offset-only ScannableRanges index to skip protected content.
            // Keeping the original text also prevents sentinel characters from
            // leaking into issue context snippets.
            if (current != null && (doc == null || ReferenceEquals(current.Document, doc)))
            {
                return current.RawText;
            }

            return doc == null ? string.Empty : doc.Content.Text;
        }

        public static List<ProtectedTextRange> GetProtectedRanges(Document doc)
        {
            var current = currentLocal.Value;
            if (current != null && (doc == null || ReferenceEquals(current.Document, doc)))
            {
                return current.ProtectedRanges;
            }

            return null;
        }

        public static int GetContentStart(Document doc)
        {
            try
            {
                return doc == null ? 0 : doc.Content.Start;
            }
            catch
            {
                return 0;
            }
        }

        public static int TextOffsetToDocumentPosition(Document doc, int textOffset)
        {
            TextSegment segment = FindTextSegment(doc, textOffset);
            if (segment != null)
            {
                return segment.DocumentStart + (textOffset - segment.TextStart);
            }

            var current = currentLocal.Value;
            int contentStart = current != null && (doc == null || ReferenceEquals(current.Document, doc))
                ? current.ContentStart
                : GetContentStart(doc);
            return contentStart + textOffset;
        }

        public static int DocumentPositionToTextOffset(Document doc, int documentPosition)
        {
            var current = currentLocal.Value;
            if (current != null && (doc == null || ReferenceEquals(current.Document, doc)) && current.TextSegments != null && current.TextSegments.Count > 0)
            {
                var segments = current.TextSegments;
                int low = 0;
                int high = segments.Count - 1;

                while (low <= high)
                {
                    int mid = low + ((high - low) >> 1);
                    TextSegment segment = segments[mid];

                    if (documentPosition >= segment.DocumentStart && documentPosition <= segment.DocumentEnd)
                    {
                        return segment.TextStart + Math.Max(0, documentPosition - segment.DocumentStart);
                    }

                    if (documentPosition < segment.DocumentStart)
                    {
                        high = mid - 1;
                    }
                    else
                    {
                        low = mid + 1;
                    }
                }
            }

            int contentStart = current != null && (doc == null || ReferenceEquals(current.Document, doc))
                ? current.ContentStart
                : GetContentStart(doc);
            return Math.Max(0, documentPosition - contentStart);
        }

        public static Range CreateRangeFromTextSpan(Document doc, int textStart, int length, string expectedText = null)
        {
            if (doc == null || textStart < 0 || length <= 0)
            {
                return null;
            }

            try
            {
                int start = TextOffsetToDocumentPosition(doc, textStart);
                int end = start + length;
                if (start < doc.Content.Start || end > doc.Content.End || end <= start)
                {
                    return null;
                }

                Range range = doc.Range(start, end);
                if (!string.IsNullOrEmpty(expectedText) && !RangeTextMatches(range, expectedText))
                {
                    return FindRangeByTextOccurrence(doc, textStart, length, expectedText);
                }

                return range;
            }
            catch
            {
                return null;
            }
        }

        public static bool RangeTextMatches(Range range, string expectedText)
        {
            if (range == null)
            {
                return false;
            }

            string actual = range.Text ?? string.Empty;
            return string.Equals(NormalizeRangeText(actual), NormalizeRangeText(expectedText), StringComparison.Ordinal);
        }

        private static string NormalizeRangeText(string text)
        {
            return (text ?? string.Empty).Replace("\r", "\n");
        }

        private static TextSegment FindTextSegment(Document doc, int textOffset)
        {
            var current = currentLocal.Value;
            if (current == null || (doc != null && !ReferenceEquals(current.Document, doc)) || current.TextSegments == null || current.TextSegments.Count == 0)
            {
                return null;
            }

            var segments = current.TextSegments;
            int low = 0;
            int high = segments.Count - 1;

            while (low <= high)
            {
                int mid = low + ((high - low) >> 1);
                TextSegment segment = segments[mid];

                if (textOffset >= segment.TextStart && textOffset < segment.TextEnd)
                {
                    return segment;
                }

                if (textOffset < segment.TextStart)
                {
                    high = mid - 1;
                }
                else
                {
                    low = mid + 1;
                }
            }

            return null;
        }

        private static Range FindRangeByTextOccurrence(Document doc, int textStart, int length, string expectedText)
        {
            TextSegment segment = FindTextSegment(doc, textStart);
            if (segment == null || string.IsNullOrEmpty(expectedText))
            {
                return null;
            }

            var current = currentLocal.Value;
            string sourceText = current == null ? string.Empty : current.RawText;
            int occurrenceIndex = CountPreviousOccurrences(
                sourceText,
                segment.TextStart,
                textStart,
                expectedText);
            if (occurrenceIndex < 0)
            {
                return null;
            }

            try
            {
                Range searchRange = doc.Range(segment.DocumentStart, segment.DocumentEnd);
                searchRange.Find.ClearFormatting();
                searchRange.Find.Text = expectedText;
                searchRange.Find.Forward = true;
                searchRange.Find.Wrap = WdFindWrap.wdFindStop;
                searchRange.Find.MatchWildcards = false;

                int found = 0;
                while (searchRange.Find.Execute())
                {
                    if (found == occurrenceIndex && RangeTextMatches(searchRange, expectedText))
                    {
                        return doc.Range(searchRange.Start, searchRange.End);
                    }

                    found++;
                    int nextStart = Math.Max(searchRange.End, searchRange.Start + 1);
                    if (nextStart >= segment.DocumentEnd)
                    {
                        break;
                    }

                    searchRange.SetRange(nextStart, segment.DocumentEnd);
                    searchRange.Find.ClearFormatting();
                    searchRange.Find.Text = expectedText;
                    searchRange.Find.Forward = true;
                    searchRange.Find.Wrap = WdFindWrap.wdFindStop;
                    searchRange.Find.MatchWildcards = false;
                }
            }
            catch
            {
            }

            return null;
        }

        private static int CountPreviousOccurrences(
            string text,
            int segmentStart,
            int beforeOffset,
            string value)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(value) ||
                segmentStart < 0 || beforeOffset < segmentStart || segmentStart >= text.Length)
            {
                return -1;
            }

            int count = 0;
            int index = segmentStart;
            while (index >= 0 && index < beforeOffset)
            {
                index = text.IndexOf(value, index, StringComparison.Ordinal);
                if (index < 0 || index >= beforeOffset)
                {
                    break;
                }

                count++;
                index += Math.Max(1, value.Length);
            }

            return count;
        }

        private static List<TextSegment> BuildTextSegments(Document doc, string rawText)
        {
            List<TextSegment> segments = new List<TextSegment>();
            if (doc == null || string.IsNullOrEmpty(rawText))
            {
                return segments;
            }

            int cursor = 0;
            try
            {
                foreach (Paragraph paragraph in doc.Paragraphs)
                {
                    string paragraphText = paragraph.Range.Text ?? string.Empty;
                    if (paragraphText.Length == 0)
                    {
                        continue;
                    }

                    int textStart = rawText.IndexOf(paragraphText, cursor, StringComparison.Ordinal);
                    if (textStart < 0)
                    {
                        textStart = cursor;
                    }

                    segments.Add(new TextSegment
                    {
                        TextStart = textStart,
                        TextEnd = textStart + paragraphText.Length,
                        DocumentStart = paragraph.Range.Start,
                        DocumentEnd = paragraph.Range.End
                    });

                    cursor = textStart + paragraphText.Length;
                }
            }
            catch
            {
            }

            return segments;
        }

        public static void RecordCandidate(string moduleType, string subtype)
        {
            ScannerRuleStats stats = GetOrCreateStats(moduleType, subtype);
            if (stats != null)
            {
                stats.CandidateCount++;
            }
        }

        public static void RecordIssue(string moduleType, string subtype)
        {
            ScannerRuleStats stats = GetOrCreateStats(moduleType, subtype);
            if (stats != null)
            {
                stats.IssueCount++;
            }
        }

        public static void RecordSkip(string moduleType, string subtype, ScannerSkipReason reason)
        {
            ScannerRuleStats stats = GetOrCreateStats(moduleType, subtype);
            if (stats == null)
            {
                return;
            }

            switch (reason)
            {
                case ScannerSkipReason.ProtectedRange:
                    stats.ProtectedSkipCount++;
                    break;
                case ScannerSkipReason.RangeMismatch:
                    stats.RangeMismatchSkipCount++;
                    break;
                case ScannerSkipReason.AlreadyCorrect:
                    stats.AlreadyCorrectSkipCount++;
                    break;
                case ScannerSkipReason.RuleFilter:
                    stats.RuleFilterSkipCount++;
                    break;
                case ScannerSkipReason.InvalidRange:
                    stats.InvalidRangeSkipCount++;
                    break;
                case ScannerSkipReason.BookmarkFailed:
                    stats.BookmarkFailedSkipCount++;
                    break;
                case ScannerSkipReason.ResultBudget:
                    stats.ResultBudgetSkipCount++;
                    break;
            }
        }

        public static ScannerStatsSnapshot GetStatsSnapshot(string moduleType)
        {
            ScannerStatsSnapshot snapshot = new ScannerStatsSnapshot();
            var ctx = currentLocal.Value;
            if (ctx == null || ctx.RuleStats == null)
            {
                return snapshot;
            }

            lock (ctx.statsLock)
            {
                foreach (ScannerRuleStats stats in ctx.RuleStats.Values)
                {
                    if (!string.IsNullOrEmpty(moduleType) && moduleType != "all" && stats.ModuleType != moduleType)
                    {
                        continue;
                    }

                    snapshot.CandidateCount += stats.CandidateCount;
                    snapshot.IssueCount += stats.IssueCount;
                    snapshot.ProtectedSkipCount += stats.ProtectedSkipCount;
                    snapshot.RangeMismatchSkipCount += stats.RangeMismatchSkipCount;
                    snapshot.AlreadyCorrectSkipCount += stats.AlreadyCorrectSkipCount;
                    snapshot.RuleFilterSkipCount += stats.RuleFilterSkipCount;
                    snapshot.InvalidRangeSkipCount += stats.InvalidRangeSkipCount;
                    snapshot.BookmarkFailedSkipCount += stats.BookmarkFailedSkipCount;
                    snapshot.ResultBudgetSkipCount += stats.ResultBudgetSkipCount;
                }
            }

            return snapshot;
        }

        public static IReadOnlyList<SnapshotTextSpan> GetScannableSpans(string text)
        {
            DocumentScanContext current = currentLocal.Value;
            if (current != null && current.Snapshot != null &&
                current.Snapshot.ScannableRanges != null)
            {
                return current.Snapshot.ScannableRanges;
            }

            if (string.IsNullOrEmpty(text))
            {
                return Array.Empty<SnapshotTextSpan>();
            }

            return new[] { new SnapshotTextSpan { Start = 0, End = text.Length } };
        }

        public static IEnumerable<Match> EnumerateMatches(Regex regex, string text)
        {
            if (regex == null || string.IsNullOrEmpty(text))
            {
                yield break;
            }

            foreach (SnapshotTextSpan span in GetScannableSpans(text))
            {
                int cursor = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                while (cursor < end)
                {
                    Match match = regex.Match(text, cursor, end - cursor);
                    if (!match.Success)
                    {
                        break;
                    }

                    yield return match;
                    int next = match.Index + Math.Max(1, match.Length);
                    if (next <= cursor)
                    {
                        next = cursor + 1;
                    }
                    cursor = next;
                }
            }
        }

        public static bool TryReserveIssue(
            string moduleType,
            string subtype,
            int start,
            int end,
            string recommendFix,
            out bool budgetExceeded)
        {
            budgetExceeded = false;
            DocumentScanContext context = currentLocal.Value;
            if (context == null)
            {
                return true;
            }

            string ruleId = DiagnosticRuleRegistry.ResolveRuleId(moduleType, subtype);
            string ruleKey = string.IsNullOrEmpty(ruleId) ? moduleType + "." + subtype : ruleId;
            var reservationKey = new IssueReservationKey(
                moduleType,
                ruleKey,
                start,
                end,
                recommendFix);

            lock (context.issueBudgetLock)
            {
                context.issueCountsByModule.TryGetValue(moduleType ?? string.Empty, out int moduleCount);
                context.issueCountsByRule.TryGetValue(ruleKey ?? string.Empty, out int ruleCount);
                if (context.acceptedIssueCount >= MaxIssuesPerScan ||
                    moduleCount >= MaxIssuesPerModule ||
                    ruleCount >= MaxIssuesPerRule)
                {
                    context.suppressedIssueCount++;
                    budgetExceeded = true;
                    return false;
                }

                // Only accepted candidates are retained in the dedupe set.
                // This keeps memory O(result budget), even when a malformed
                // million-character document produces hundreds of thousands
                // of additional candidates after a rule reaches its cap.
                if (!context.reservedIssues.Add(reservationKey))
                {
                    return false;
                }

                context.acceptedIssueCount++;
                context.issueCountsByModule[moduleType ?? string.Empty] = moduleCount + 1;
                context.issueCountsByRule[ruleKey ?? string.Empty] = ruleCount + 1;
                return true;
            }
        }

        public int SuppressedIssueCount
        {
            get
            {
                lock (issueBudgetLock)
                {
                    return suppressedIssueCount;
                }
            }
        }

        private static ScannerRuleStats GetOrCreateStats(string moduleType, string subtype)
        {
            var ctx = currentLocal.Value;
            if (ctx == null || ctx.RuleStats == null)
            {
                return null;
            }

            string ruleId = DiagnosticRuleRegistry.ResolveRuleId(moduleType, subtype);
            string key = string.IsNullOrEmpty(ruleId) ? moduleType + "." + subtype : ruleId;

            lock (ctx.statsLock)
            {
                if (!ctx.RuleStats.ContainsKey(key))
                {
                    ctx.RuleStats[key] = new ScannerRuleStats
                    {
                        ModuleType = moduleType,
                        RuleId = ruleId
                    };
                }

                return ctx.RuleStats[key];
            }
        }

        public void Dispose()
        {
            currentLocal.Value = previous;
        }

        private sealed class TextSegment
        {
            public int TextStart { get; set; }
            public int TextEnd { get; set; }
            public int DocumentStart { get; set; }
            public int DocumentEnd { get; set; }
        }

        private struct IssueReservationKey : IEquatable<IssueReservationKey>
        {
            private readonly string moduleType;
            private readonly string ruleKey;
            private readonly int start;
            private readonly int end;
            private readonly string recommendFix;

            public IssueReservationKey(string module, string rule, int issueStart, int issueEnd, string fix)
            {
                moduleType = module ?? string.Empty;
                ruleKey = rule ?? string.Empty;
                start = issueStart;
                end = issueEnd;
                recommendFix = fix ?? string.Empty;
            }

            public bool Equals(IssueReservationKey other)
            {
                return start == other.start && end == other.end &&
                       string.Equals(moduleType, other.moduleType, StringComparison.Ordinal) &&
                       string.Equals(ruleKey, other.ruleKey, StringComparison.Ordinal) &&
                       string.Equals(recommendFix, other.recommendFix, StringComparison.Ordinal);
            }

            public override bool Equals(object obj)
            {
                return obj is IssueReservationKey other && Equals(other);
            }

            public override int GetHashCode()
            {
                unchecked
                {
                    int hash = 17;
                    hash = hash * 31 + moduleType.GetHashCode();
                    hash = hash * 31 + ruleKey.GetHashCode();
                    hash = hash * 31 + start;
                    hash = hash * 31 + end;
                    hash = hash * 31 + recommendFix.GetHashCode();
                    return hash;
                }
            }
        }
    }
}

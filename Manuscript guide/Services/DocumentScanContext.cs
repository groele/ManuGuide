using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    public sealed class DocumentScanContext : IDisposable
    {
        private static readonly System.Threading.AsyncLocal<DocumentScanContext> currentLocal = new System.Threading.AsyncLocal<DocumentScanContext>();
        internal static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(2);
        private readonly CancellationToken cancellationToken;

        internal static CancellationToken CurrentToken => currentLocal.Value?.cancellationToken ?? CancellationToken.None;

        internal static void CheckCancellation()
        {
            currentLocal.Value?.cancellationToken.ThrowIfCancellationRequested();
        }

        private readonly object statsLock = new object();
        private readonly object issueBudgetLock = new object();
        private readonly Dictionary<string, int> issueCountsByModule = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, int> issueCountsByRule = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<IssueReservationKey> reservedIssues = new HashSet<IssueReservationKey>();
        private const int MaxIssuesPerRule = 500;
        private const int MaxIssuesPerModule = 2000;
        internal const int MaxIssuesPerScan = 5000;
        private readonly int capacity = MaxIssuesPerScan;
        private readonly ReviewScope reviewScope;
        private readonly bool moduleWorker;
        private string lastModule, lastSubtype;
        private ScannerRuleStats lastStats;
        private List<ProtectedTextRange> protectedRanges;
        internal JournalPrecedence JournalPriority { get; set; }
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

        private DocumentScanContext(Document doc, DocumentSnapshot snapshot, CancellationToken token, int remaining,
            ReviewScope scope = null, bool moduleWorker = false)
        {
            this.moduleWorker = moduleWorker;
            cancellationToken = token;
            capacity = remaining;
            token.ThrowIfCancellationRequested();
            if (scope != null && scope.End > snapshot.FullText.Length)
                throw new InvalidOperationException("选区已超出文稿范围，请重新选择正文。");
            reviewScope = scope;
            Document = doc;
            Snapshot = snapshot;
            ContentStart = snapshot.ContentStart;
            RawText = snapshot.FullText;
            if (!moduleWorker) ProtectedRanges = new List<ProtectedTextRange>(snapshot.ProtectedRanges.Ranges);
            RuleStats = new Dictionary<string, ScannerRuleStats>();

            // Snapshot offsets are relative to ContentStart. Only the legacy live
            // context needs paragraph mappings.
            previous = currentLocal.Value;
            currentLocal.Value = this;
        }

        public Document Document { get; private set; }
        public DocumentSnapshot Snapshot { get; private set; }
        internal static DocumentSnapshot RequireSnapshot() =>
            Current?.Snapshot ?? throw new InvalidOperationException("请通过扫描任务读取文档快照。");
        public int ContentStart { get; private set; }
        public string RawText { get; private set; }
        // Most scanners query the snapshot's shared immutable interval index.
        // Only legacy consumers require their own mutable list.
        public List<ProtectedTextRange> ProtectedRanges
        {
            get
            {
                if (moduleWorker && protectedRanges == null)
                    protectedRanges = new List<ProtectedTextRange>(Snapshot.ProtectedRanges.Ranges);
                return protectedRanges;
            }
            private set { protectedRanges = value; }
        }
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
            return Begin(doc, snapshot, CancellationToken.None);
        }

        public static DocumentScanContext Begin(Document doc, DocumentSnapshot snapshot, CancellationToken token)
        {
            return new DocumentScanContext(doc, snapshot, token, MaxIssuesPerScan);
        }

        internal static DocumentScanContext BeginBatch(DocumentSnapshot snapshot, CancellationToken token, int used)
        {
            return BeginScopedBatch(snapshot, token, used, null);
        }

        internal static DocumentScanContext BeginScopedBatch(DocumentSnapshot snapshot, CancellationToken token,
            int used, ReviewScope scope) =>
            new DocumentScanContext(null, snapshot, token, Math.Max(0, MaxIssuesPerScan - used), scope);

        // Each parallel worker receives a different context. Global fairness is
        // enforced by ScanReduction after the module finishes, never by lock order.
        internal static DocumentScanContext BeginModule(DocumentSnapshot snapshot, CancellationToken token,
            int capacity, ReviewScope scope, JournalPrecedence priority) =>
            new DocumentScanContext(null, snapshot, token, Math.Min(capacity, MaxIssuesPerModule), scope, true)
            { JournalPriority = priority };

        // The complete snapshot supplies document-wide evidence. Only candidate positions
        // consume selection budgets. Boundary overlaps must survive for conflict detection.
        internal static bool IntersectsScope(int start, int end)
        {
            var scope = currentLocal.Value?.reviewScope;
            return scope == null || (end > start && start < scope.End && end > scope.Start);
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
                    // A repeated word is not a reliable anchor after edits or field expansion.
                    // Never run a synchronous paragraph-wide Word Find loop on a mismatch.
                    return null;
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

            var token = CurrentToken;
            foreach (SnapshotTextSpan span in GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (start >= end) continue;
                // NextMatch keeps the original region and lookbehind boundaries.
                for (Match match = regex.Match(text, start, end - start);
                     match.Success && match.Index < end; match = match.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    yield return match;
                    token.ThrowIfCancellationRequested();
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

            if (context.reviewScope != null && !IntersectsScope(start, end)) return false;
            string ruleId = context.moduleWorker && context.lastStats != null &&
                context.lastModule == moduleType && context.lastSubtype == subtype
                ? context.lastStats.RuleId : DiagnosticRuleRegistry.ResolveRuleId(moduleType, subtype);
            string ruleKey = string.IsNullOrEmpty(ruleId) ? moduleType + "." + subtype : ruleId;
            // Journal conflicts are neither results nor truncated matches.
            if (context.JournalPriority?.Conflicts(moduleType, subtype, ruleKey, start, end, recommendFix) == true)
            {
                RecordSkip(moduleType, subtype, ScannerSkipReason.RuleFilter);
                return false;
            }
            var reservationKey = new IssueReservationKey(
                moduleType,
                ruleKey,
                start,
                end,
                recommendFix);

            if (context.moduleWorker)
                return context.Reserve(moduleType, ruleKey, reservationKey, out budgetExceeded);
            lock (context.issueBudgetLock)
                return context.Reserve(moduleType, ruleKey, reservationKey, out budgetExceeded);
        }

        private bool Reserve(string moduleType, string ruleKey, IssueReservationKey reservationKey,
            out bool budgetExceeded)
        {
            budgetExceeded = false;
            int moduleCount = 0;
            if (!moduleWorker) issueCountsByModule.TryGetValue(moduleType ?? string.Empty, out moduleCount);
            issueCountsByRule.TryGetValue(ruleKey ?? string.Empty, out int ruleCount);
            int ruleLimit = ruleKey == "ital.variable_italic" ? 300 :
                ruleKey == "ital.existing_italics_review" ? 150 : MaxIssuesPerRule;
            if (acceptedIssueCount >= capacity || moduleCount >= MaxIssuesPerModule || ruleCount >= ruleLimit)
            {
                suppressedIssueCount++;
                budgetExceeded = true;
                return false;
            }
            // Never retain rejected candidates on dense manuscripts.
            if (!reservedIssues.Add(reservationKey)) return false;
            acceptedIssueCount++;
            if (!moduleWorker) issueCountsByModule[moduleType ?? string.Empty] = moduleCount + 1;
            issueCountsByRule[ruleKey ?? string.Empty] = ruleCount + 1;
            return true;
        }

        // Some scanners cap retained positions before a frequency decision.
        // Count the overflow only once those matches qualify as findings.
        internal static void RecordOmittedCandidates(string moduleType, string subtype, int count)
        {
            var context = currentLocal.Value;
            if (count <= 0 || context == null) return;
            lock (context.issueBudgetLock)
            {
                context.suppressedIssueCount += count;
            }

            var stats = GetOrCreateStats(moduleType, subtype);
            if (stats == null) return;
            lock (context.statsLock)
            {
                stats.CandidateCount += count;
                stats.ResultBudgetSkipCount += count;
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

            if (ctx.moduleWorker && ctx.lastStats != null && ctx.lastModule == moduleType && ctx.lastSubtype == subtype)
                return ctx.lastStats;
            string ruleId = DiagnosticRuleRegistry.ResolveRuleId(moduleType, subtype);
            string key = string.IsNullOrEmpty(ruleId) ? moduleType + "." + subtype : ruleId;

            lock (ctx.statsLock)
            {
                if (!ctx.RuleStats.TryGetValue(key, out var stats))
                {
                    ctx.RuleStats[key] = stats = new ScannerRuleStats
                    {
                        ModuleType = moduleType,
                        RuleId = ruleId
                    };
                }

                if (ctx.moduleWorker)
                {
                    ctx.lastModule = moduleType;
                    ctx.lastSubtype = subtype;
                    ctx.lastStats = stats;
                }
                return stats;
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

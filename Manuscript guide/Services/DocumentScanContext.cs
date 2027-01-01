using System;
using System.Collections.Generic;
using System.Threading;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public sealed partial class DocumentScanContext : IDisposable
    {
        private static readonly System.Threading.AsyncLocal<DocumentScanContext> currentLocal = new System.Threading.AsyncLocal<DocumentScanContext>();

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
    }
}

using System;
using System.Collections.Generic;

namespace Manuscript_guide.Models
{
    [Flags]
    public enum SnapshotFeatures
    {
        None = 0,
        Text = 1 << 0,
        Paragraphs = 1 << 1,
        ProtectedRanges = 1 << 2,
        Italics = 1 << 3,
        Subscripts = 1 << 4,
        Superscripts = 1 << 5,
        OMaths = 1 << 6,
        StandardText = Text | Paragraphs | ProtectedRanges,
        All = StandardText | Italics | Subscripts | Superscripts | OMaths
    }

    public sealed class FormattingIndex
    {
        public static readonly FormattingIndex Empty = new FormattingIndex();

        private readonly List<(int Start, int End)> _ranges = new List<(int, int)>();
        private (int Start, int End)[] _sortedRanges = Array.Empty<(int, int)>();

        public IReadOnlyList<(int Start, int End)> Ranges => _sortedRanges;

        public void AddRange(int start, int end)
        {
            if (end > start)
            {
                _ranges.Add((start, end));
            }
        }

        public void SortAndMerge()
        {
            _ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
            int used = 0;
            for (int i = 0; i < _ranges.Count; i++)
            {
                var next = _ranges[i];
                if (used > 0 && _ranges[used - 1].End >= next.Start)
                {
                    var last = _ranges[used - 1];
                    _ranges[used - 1] = (last.Start, Math.Max(last.End, next.End));
                }
                else _ranges[used++] = next;
            }
            _ranges.RemoveRange(used, _ranges.Count - used);
            _sortedRanges = _ranges.ToArray();
        }

        public bool IsSpanFullyCovered(int start, int end)
        {
            if (_sortedRanges.Length == 0) return false;

            int low = 0;
            int high = _sortedRanges.Length - 1;
            while (low <= high)
            {
                int mid = low + (high - low) / 2;
                var r = _sortedRanges[mid];
                if (r.Start <= start && r.End >= end)
                {
                    return true;
                }
                if (r.Start > start)
                {
                    high = mid - 1;
                }
                else
                {
                    low = mid + 1;
                }
            }
            return false;
        }

        public bool HasAnyFormatting(int start, int end)
        {
            if (_sortedRanges.Length == 0) return false;

            int low = 0;
            int high = _sortedRanges.Length - 1;
            int normalizedEnd = Math.Max(start + 1, end);

            while (low <= high)
            {
                int mid = low + (high - low) / 2;
                var r = _sortedRanges[mid];
                if (r.End > start && r.Start < normalizedEnd)
                {
                    return true;
                }
                if (r.Start >= normalizedEnd)
                {
                    high = mid - 1;
                }
                else
                {
                    low = mid + 1;
                }
            }
            return false;
        }
    }

    public sealed class ParagraphRange
    {
        public int Start { get; set; }
        public int End { get; set; }
    }

    public sealed class SnapshotTextSpan
    {
        public int Start { get; set; }
        public int End { get; set; }
    }

    public sealed class DocumentSnapshot
    {
        // Null means the available indexes cover the entire scannable text.
        // A targeted index is valid only for its frozen settings and module.
        public string FormattingScope { get; internal set; }
        public int FormattingQueryCount { get; internal set; }

        internal DocumentSnapshot WithoutFormatting()
        {
            var copy = (DocumentSnapshot)MemberwiseClone();
            copy.SnapshotId = Guid.NewGuid().ToString("N");
            copy.Features &= ~Services.DocumentSnapshotBuilder.FontFeatures;
            copy.FormattingScope = null;
            copy.FormattingQueryCount = 0;
            copy.Italics = copy.Subscripts = copy.Superscripts = FormattingIndex.Empty;
            return copy;
        }

        internal DocumentSnapshot WithFormatting(SnapshotFeatures features, Services.FormattingQueryPlan plan, string module)
        {
            var copy = (DocumentSnapshot)MemberwiseClone();
            copy.SnapshotId = Guid.NewGuid().ToString("N");
            copy.Features = features;
            copy.Warnings = new List<string>(Warnings);
            if (plan != null && !plan.FullIndex)
            {
                copy.FormattingScope = module;
                copy.FormattingQueryCount = plan.Italics.Count + plan.Subscripts.Count;
            }
            return copy;
        }

        public string SnapshotId { get; set; } = Guid.NewGuid().ToString("N");
        public DateTime CreatedAt { get; set; } = DateTime.UtcNow;
        public SnapshotFeatures Features { get; set; } = SnapshotFeatures.None;
        public bool IsComplete { get; set; } = true;
        public List<string> Warnings { get; set; } = new List<string>();
        public bool WasDocumentSaved { get; set; }
        public DateTime SourceFileWriteTimeUtc { get; set; } = DateTime.MinValue;

        public int ContentStart { get; set; }
        public int ContentEnd { get; set; }

        // Word's visible text omits field instructions and expands end-of-cell
        // marks. Keep it for version checks, never use it as a Word coordinate.
        public string SourceText { get; set; }
        public string FullText { get; set; } = string.Empty;

        public IReadOnlyList<ParagraphRange> Paragraphs { get; set; } = Array.Empty<ParagraphRange>();
        public IReadOnlyList<SnapshotTextSpan> ScannableRanges { get; set; } = Array.Empty<SnapshotTextSpan>();
        public ProtectedRangeIndex ProtectedRanges { get; set; } = ProtectedRangeIndex.Empty;
        public FormattingIndex Italics { get; set; } = FormattingIndex.Empty;
        public FormattingIndex Subscripts { get; set; } = FormattingIndex.Empty;
        public FormattingIndex Superscripts { get; set; } = FormattingIndex.Empty;
        public FormattingIndex OMaths { get; set; } = FormattingIndex.Empty;
    }
}

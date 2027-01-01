using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace Manuscript_guide.Models
{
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

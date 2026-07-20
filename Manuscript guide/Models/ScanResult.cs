using System;
using System.Collections.Generic;

namespace Manuscript_guide.Models
{
    /// <summary>
    /// Couples issues with the exact immutable snapshot that produced them.
    /// Keeping this lease avoids rebuilding the Word document model during
    /// navigation and correction.
    /// </summary>
    public sealed class ScanResult
    {
        public DocumentSnapshot Snapshot { get; set; } = new DocumentSnapshot();
        public List<IssueItem> Issues { get; set; } = new List<IssueItem>();
        public TimeSpan SnapshotDuration { get; set; }
        public TimeSpan ScanDuration { get; set; }
    }
}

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
        public List<string> FailedModules { get; set; } = new List<string>();
        public List<string> Warnings { get; set; } = new List<string>();
        public bool IsComplete { get; set; } = true;
        public bool UsedSnapshotCache { get; set; }
        public bool UsedResultCache { get; set; }
        public bool WasTruncated { get; set; }
        public int SuppressedIssueCount { get; set; }
        public TimeSpan TotalDuration { get; set; }
        public TimeSpan StructureDuration { get; set; }
        public TimeSpan FormattingDuration { get; set; }
        public TimeSpan SnapshotDuration { get; set; }
        public TimeSpan ScanDuration { get; set; }
    }
}

using System.Collections.Generic;


namespace Manuscript_guide.Services
{
    public class IssueBackup
    {
        public string IssueId { get; set; }
        public string BookmarkName { get; set; }
        public string OriginalText { get; set; }
        internal string AppliedText { get; set; }
        internal int ExpectedStart { get; set; }
        internal List<NativeRun> OriginalRuns { get; set; }
        internal List<NativeRun> AppliedRuns { get; set; }
        internal bool Marked { get; set; }
    }
}

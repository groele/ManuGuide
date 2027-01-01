using System.Text;

namespace Manuscript_guide.Services
{
    public sealed class ScannerRuleStats
    {
        public string ModuleType { get; set; }
        public string RuleId { get; set; }
        public int CandidateCount { get; set; }
        public int IssueCount { get; set; }
        public int ProtectedSkipCount { get; set; }
        public int RangeMismatchSkipCount { get; set; }
        public int AlreadyCorrectSkipCount { get; set; }
        public int RuleFilterSkipCount { get; set; }
        public int InvalidRangeSkipCount { get; set; }
        public int BookmarkFailedSkipCount { get; set; }
        public int ResultBudgetSkipCount { get; set; }

        public int SkippedCount
        {
            get
            {
                return ProtectedSkipCount + RangeMismatchSkipCount + AlreadyCorrectSkipCount +
                       RuleFilterSkipCount + InvalidRangeSkipCount + BookmarkFailedSkipCount + ResultBudgetSkipCount;
            }
        }
    }
}

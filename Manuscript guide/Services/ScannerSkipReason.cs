using System.Text;

namespace Manuscript_guide.Services
{
    public enum ScannerSkipReason
    {
        ProtectedRange,
        RangeMismatch,
        AlreadyCorrect,
        RuleFilter,
        InvalidRange,
        BookmarkFailed,
        ResultBudget
    }
}

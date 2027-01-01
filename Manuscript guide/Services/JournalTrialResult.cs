using System.Text;

namespace Manuscript_guide.Services
{
    // No clipboard, traces, undo state, file path, sample or profile is retained in the result.
    internal sealed class JournalTrialResult
    {
        internal string Summary { get; }
        internal string Details { get; }
        internal int ReviewCount { get; }
        internal int UnknownCount { get; }

        internal JournalTrialDelta Delta { get; }

        internal JournalTrialResult(string summary, string details, int reviews, int unknown, JournalTrialDelta delta = null)
        {
            Summary = summary;
            Details = details;
            ReviewCount = reviews;
            UnknownCount = unknown;
            Delta = delta;
        }
    }
}

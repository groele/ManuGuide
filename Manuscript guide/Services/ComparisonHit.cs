using System.Globalization;

namespace Manuscript_guide.Services
{
    // Matches use source-side coordinates. Swapping the two panes only changes reading order.
    internal sealed class ComparisonHit
    {
        internal ComparisonRow Row;
        internal bool Left;
        internal int Start, End;
    }
}

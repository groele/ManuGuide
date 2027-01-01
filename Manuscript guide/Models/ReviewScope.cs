using System;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Models
{
    // Half-open offsets in Word's main story, relative to Content.Start.
    internal sealed class ReviewScope
    {
        internal int Start { get; }
        internal int End { get; }
        internal ReviewScope(int start, int end)
        {
            if (start < 0 || end <= start) throw new ArgumentOutOfRangeException(nameof(end));
            Start = start;
            End = end;
        }
        internal bool Contains(IssueItem item) => item != null &&
            item.Start >= Start && item.End <= End && item.End > item.Start;
    }
}

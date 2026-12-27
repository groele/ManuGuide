using System.Collections.Generic;

namespace Manuscript_guide.Models
{
    // Keep initial rows for fast visual feedback. No references to later
    // batches survive here, and no actionable result is produced by this type.
    internal sealed class ScanPreview
    {
        internal const int Limit = 64;
        private readonly ReviewScope scope;
        internal readonly List<IssueItem> Rows = new List<IssueItem>(Limit);
        internal int Count { get; private set; }

        internal ScanPreview(ReviewScope scope) { this.scope = scope; }

        internal bool Add(IReadOnlyList<IssueItem> batch, bool showRows)
        {
            int before = Rows.Count;
            foreach (var item in batch)
            {
                if (item == null || item.IsIgnored || (scope != null && !scope.Contains(item))) continue;
                Count++;
                if (showRows && Rows.Count < Limit) Rows.Add(item);
            }
            return before != Rows.Count;
        }
    }
}

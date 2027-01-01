using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Manuscript_guide.Services
{
    internal sealed class ManuscriptComparison
    {
        internal string Summary { get; set; }
        internal DocumentFormatComparison Layout { get; set; } = new DocumentFormatComparison();
        internal IReadOnlyList<ComparisonRow> Rows { get; }
        internal IReadOnlyList<ComparisonRow> Changes { get; }
        internal int IndexOf(ComparisonRow row) => row.Position;
        internal bool Complete { get; }
        internal int SearchVolume { get; }
        internal ManuscriptComparison(string summary, List<ComparisonRow> rows = null)
        {
            Summary = summary;
            Complete = rows != null;
            Rows = rows ?? new List<ComparisonRow>();
            foreach (var row in Rows) SearchVolume += 2 + (row.Left?.Length ?? 0) + (row.Right?.Length ?? 0);
            Changes = Rows.Where(r => r.Changed).ToArray();
            for (int i = 0; i < Changes.Count; i++) Changes[i].Position = i;
        }
    }
}

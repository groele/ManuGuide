using System.Collections.Generic;
using System.Linq;
using Manuscript_guide.Services;

namespace ManuGuide
{
    /// <summary>Contains the redacted report, counts and stable IDs. No manuscript snapshot or path.</summary>
    public sealed class AuditResult
    {
        internal AuditResult(SubmissionReport report, DocumentEvidence evidence)
        {
            Evidence = evidence;
            Summary = report.Summary;
            Html = report.ToHtml();
            var textRows = report.Groups.Skip(1).SelectMany(group => group.Rows).ToList();
            TextReviewCount = textRows.Count(row => row.Level == SubmissionLevel.Attention || row.Level == SubmissionLevel.Review);
            TextUnknownCount = textRows.Count(row => row.Level == SubmissionLevel.Unknown);
            TextCheckIds = textRows.Select(row => row.CheckId).ToList().AsReadOnly();
        }

        public DocumentEvidence Evidence { get; }
        public string Summary { get; }
        public string Html { get; }
        public int TextReviewCount { get; }
        public int TextUnknownCount { get; }
        public IReadOnlyList<string> TextCheckIds { get; }
    }
}

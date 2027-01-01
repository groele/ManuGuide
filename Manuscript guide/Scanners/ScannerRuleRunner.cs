using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public static class ScannerRuleRunner
    {
        public static void AddRegexIssues(
            Document doc,
            string text,
            string moduleType,
            string subtype,
            Regex regex,
            List<IssueItem> issues,
            Func<ScannerMatch, ScannerIssueSpec> createSpec)
        {
            if (regex == null || issues == null || createSpec == null || string.IsNullOrEmpty(text))
            {
                return;
            }

            foreach (Match match in DocumentScanContext.EnumerateMatches(regex, text))
            {
                ScannerIssueSpec spec = createSpec(new ScannerMatch(match));
                if (spec == null)
                {
                    DocumentScanContext.RecordCandidate(moduleType, subtype);
                    DocumentScanContext.RecordSkip(moduleType, subtype, ScannerSkipReason.RuleFilter);
                    continue;
                }

                string effectiveSubtype = string.IsNullOrEmpty(spec.Subtype) ? subtype : spec.Subtype;
                IssueItem issue = IssueMatchFactory.Create(
                    doc,
                    text,
                    moduleType,
                    effectiveSubtype,
                    spec.Start,
                    spec.Length,
                    spec.OriginalText,
                    spec.RecommendFix,
                    spec.Description);
                if (issue != null)
                {
                    issues.Add(issue);
                }
            }
        }
    }
}

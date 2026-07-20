using System.Collections.Generic;

namespace Manuscript_guide.Models
{
    public static class MutationPlan
    {
        public static List<IssueItem> BuildDescending(List<IssueItem> issues)
        {
            return BuildDescending(issues, out _);
        }

        public static List<IssueItem> BuildDescending(List<IssueItem> issues, out int overlappingIssueCount)
        {
            var sorted = new List<IssueItem>(issues);
            sorted.Sort((a, b) => b.Start.CompareTo(a.Start));
            var nonOverlapping = new List<IssueItem>(sorted.Count);
            int nextHigherStart = int.MaxValue;
            overlappingIssueCount = 0;
            foreach (IssueItem issue in sorted)
            {
                if (issue == null || issue.End <= issue.Start)
                {
                    continue;
                }

                if (issue.End > nextHigherStart)
                {
                    overlappingIssueCount++;
                    continue;
                }

                nonOverlapping.Add(issue);
                nextHigherStart = issue.Start;
            }

            return nonOverlapping;
        }
    }
}

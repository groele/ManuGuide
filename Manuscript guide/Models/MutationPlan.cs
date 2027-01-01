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
            if (issues == null) throw new System.ArgumentNullException(nameof(issues));
            var sorted = issues.FindAll(i => i != null && i.Start >= 0 && i.End > i.Start);
            sorted.Sort((a, b) => a.Start == b.Start ? b.End.CompareTo(a.End) : b.Start.CompareTo(a.Start));
            var nonOverlapping = new List<IssueItem>(sorted.Count);
            int nextHigherStart = int.MaxValue;
            overlappingIssueCount = 0;
            foreach (IssueItem issue in sorted)
            {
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

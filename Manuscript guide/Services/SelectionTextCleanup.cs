using System;
using System.Threading;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    // An explicit, selection-only operation. It never registers a global scan rule.
    internal static class SelectionTextCleanup
    {
        private const string English = "selection_english";
        private const string Chinese = "selection_han";
        private const string Mark = "selection_mark";
        private const int Limit = 500;
        private static bool Han(char c) => (c >= '\u3400' && c <= '\u4dbf') || (c >= '\u4e00' && c <= '\u9fff');
        private static bool Latin(char c) => (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
        private static bool Punctuation(char c) => "，。；：！？、".IndexOf(c) >= 0;
        private static bool Break(char c) => c == '\r' || c == '\n' || c == '\v';

        private static string Classify(char left, char right, int count)
        {
            if (count < 1 || count > 3) return null;
            if (Latin(left) && Latin(right) && count > 1) return English;
            if (Han(left) && Han(right)) return Chinese;
            if ((Han(left) && Punctuation(right)) || (Punctuation(left) && Han(right))) return Mark;
            return null;
        }

        internal static ScanResult Scan(DocumentSnapshot snapshot, ReviewScope scope, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var result = new ScanResult { Snapshot = snapshot };
            const SnapshotFeatures required = SnapshotFeatures.StandardText | SnapshotFeatures.OMaths;
            if (snapshot == null || !snapshot.IsComplete || (snapshot.Features & required) != required ||
                scope == null || scope.End > snapshot.FullText.Length)
            {
                result.IsComplete = false;
                result.Warnings.Add("选区或保护信息不完整，请重新选中正文。");
                return result;
            }

            string text = snapshot.FullText;
            int lineEnd = -1;
            bool unsafeLine = false;
            foreach (var span in snapshot.ScannableRanges)
            {
                token.ThrowIfCancellationRequested();
                int from = Math.Max(span.Start, scope.Start), to = Math.Min(span.End, scope.End);
                for (int i = from; i < to;)
                {
                    if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
                    if (text[i] != ' ') { i++; continue; }
                    int gap = i;
                    while (i < to && text[i] == ' ')
                    {
                        if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
                        i++;
                    }
                    if (gap == from || i == to || i - gap > 3) continue;
                    char left = text[gap - 1], right = text[i];
                    string kind = Classify(left, right, i - gap);
                    if (kind == null || snapshot.ProtectedRanges.Intersects(gap - 1, i + 1) ||
                        snapshot.OMaths.HasAnyFormatting(gap - 1, i + 1)) continue;
                    // Ignore spaced headings, initials and isolated variables.
                    if (kind != Mark)
                    {
                        bool hasLeft = gap - 2 >= from && (kind == English ? Latin(text[gap - 2]) : Han(text[gap - 2]));
                        bool hasRight = i + 1 < to && (kind == English ? Latin(text[i + 1]) : Han(text[i + 1]));
                        if (!hasLeft && !hasRight) continue;
                    }
                    // A tab or code delimiter outside the selection can still identify a layout line.
                    if (gap >= lineEnd)
                    {
                        int start = gap;
                        while (start > 0 && !Break(text[start - 1]))
                        {
                            if ((start & 1023) == 0) token.ThrowIfCancellationRequested();
                            start--;
                        }
                        unsafeLine = false;
                        lineEnd = start;
                        while (lineEnd < text.Length && !Break(text[lineEnd]))
                        {
                            if ((lineEnd & 1023) == 0) token.ThrowIfCancellationRequested();
                            if ("\t\a|\\/@=$\u0060".IndexOf(text[lineEnd]) >= 0) unsafeLine = true;
                            lineEnd++;
                        }
                        if (lineEnd + 1 < text.Length && text[lineEnd + 1] == '\a') unsafeLine = true;
                    }
                    if (unsafeLine) continue;
                    if (result.Issues.Count >= Limit)
                    {
                        result.WasTruncated = true;
                        result.SuppressedIssueCount++;
                        continue;
                    }

                    // Anchor on a single unchanged character, so consecutive fixes never overlap.
                    string original = text.Substring(gap - 1, i - gap + 1);
                    string replacement = left + (kind == English ? " " : "");
                    var issue = new IssueItem
                    {
                        Type = "cleanup", Subtype = kind, Start = gap - 1, End = i,
                        OriginalText = original, RecommendFix = replacement,
                        Context = "【" + original + "】" + right,
                        Desc = (original + right).Replace(' ', '·') + " → " + (replacement + right).Replace(' ', '·')
                    };
                    Enrich(issue);
                    result.Issues.Add(issue);
                }
            }
            return result;
        }

        // Recheck the exact edit when the existing review pipeline refreshes metadata.
        internal static bool Enrich(IssueItem issue)
        {
            if (issue?.Type != "cleanup") return false;
            string kind = issue.Subtype;
            if (kind != English && kind != Chinese && kind != Mark) return false;
            issue.RuleId = "cleanup." + kind;
            issue.RuleTitle = kind == English ? "英文连续空格" : kind == Chinese ? "汉字间空格" : "中文标点空格";
            issue.MatchReason = issue.Desc;
            string source = issue.OriginalText;
            issue.CanAutoFix = source != null && source.Length >= 2 && source.Length <= 4 &&
                source.Length == issue.End - issue.Start && source.Substring(1) == new string(' ', source.Length - 1) &&
                issue.Context != null && issue.Context.Length == source.Length + 3 &&
                issue.Context.StartsWith("【" + source + "】", StringComparison.Ordinal) &&
                Classify(source[0], issue.Context[issue.Context.Length - 1], source.Length - 1) == kind &&
                issue.RecommendFix == source[0] + (kind == English ? " " : "");
            issue.AutoFixReason = issue.CanAutoFix ? null : "建议已变化，请重新整理选区。";
            return true;
        }
    }
}

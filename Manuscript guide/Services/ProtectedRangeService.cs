using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static partial class ProtectedRangeService
    {
        private const int UiSliceBudgetMilliseconds = 32;
        // Only cache pure text analysis. Word fields, equations and objects can
        // move without changing text, document length or collection counts.
        private static ConditionalWeakTable<object, TextEvidence> textEvidence =
            new ConditionalWeakTable<object, TextEvidence>();

        public static void InvalidateCache() =>
            Interlocked.Exchange(ref textEvidence, new ConditionalWeakTable<object, TextEvidence>());

        public static bool IsProtectionEnabled()
        {
            return IsReferenceProtectionEnabled() || IsFormulaProtectionEnabled();
        }

        public static bool IsReferenceProtectionEnabled()
        {
            return SettingsManager.IsRuleEnabled("global", "filter_references_and_citations");
        }

        public static bool IsFormulaProtectionEnabled()
        {
            return SettingsManager.IsRuleEnabled("global", "skip_latex_formula_regions");
        }

        public static bool ShouldMarkSkippedFormulaRegions()
        {
            return IsFormulaProtectionEnabled() &&
                   SettingsManager.IsRuleEnabled("global", "mark_skipped_formula_regions");
        }

        public static bool IsRangeProtected(Range range)
        {
            try
            {
                return range == null || range.StoryType != WdStoryType.wdMainTextStory ||
                    IsRangeProtected(range.Document, range.Start, range.End);
            }
            catch (Exception) { return true; }
        }

        public static bool IsRangeProtected(Document doc, int start, int end)
        {
            if (doc == null || start < 0 || end < start) return true;
            try
            {
                if (!IsProtectionEnabled()) return false;
                var context = DocumentScanContext.Current;
                if (context?.Snapshot != null && ReferenceEquals(context.Document, doc) &&
                    (!context.Snapshot.IsComplete || (context.Snapshot.Features & SnapshotFeatures.ProtectedRanges) == 0))
                    return true;
                return IntersectsAnyRange(GetProtectedRanges(doc), start, end);
            }
            catch (Exception) { return true; }
        }

        public static bool IntersectsAnyRange(IReadOnlyList<ProtectedTextRange> ranges, int start, int end)
        {
            if (ranges == null || ranges.Count == 0)
            {
                return false;
            }

            int normalizedEnd = Math.Max(start + 1, end);
            int low = 0;
            int high = ranges.Count - 1;
            while (low <= high)
            {
                int mid = low + ((high - low) >> 1);
                ProtectedTextRange range = ranges[mid];
                if (range.End > start && range.Start < normalizedEnd)
                {
                    return true;
                }
                if (range.Start >= normalizedEnd)
                {
                    high = mid - 1;
                }
                else
                {
                    low = mid + 1;
                }
            }
            return false;
        }

        public static List<IssueItem> FilterIssues(Document doc, List<IssueItem> issues)
        {
            if (!IsProtectionEnabled() || issues == null || issues.Count == 0)
            {
                return issues ?? new List<IssueItem>();
            }

            List<ProtectedTextRange> protectedRanges = DocumentScanContext.GetProtectedRanges(doc) ?? GetProtectedRanges(doc);
            if (protectedRanges.Count == 0)
            {
                return issues;
            }

            List<IssueItem> filtered = new List<IssueItem>();
            foreach (IssueItem issue in issues)
            {
                if (issue == null)
                {
                    continue;
                }

                int start = DocumentScanContext.TextOffsetToDocumentPosition(doc, issue.Start);
                int end = DocumentScanContext.TextOffsetToDocumentPosition(doc, issue.End);
                if (!IntersectsAnyRange(protectedRanges, start, end))
                {
                    filtered.Add(issue);
                }
            }

            return filtered;
        }

        public static List<ProtectedTextRange> GetProtectedRanges(Document doc)
        {
            if (doc == null)
            {
                return new List<ProtectedTextRange>();
            }

            List<ProtectedTextRange> activeRanges = DocumentScanContext.GetProtectedRanges(doc);
            if (activeRanges != null)
            {
                return activeRanges;
            }

            string documentText = doc.Content.Text ?? string.Empty;
            return GetProtectedRanges(doc, documentText);
        }

        public static List<ProtectedTextRange> GetProtectedRanges(Document doc, string documentText)
        {
            if (doc == null)
            {
                return new List<ProtectedTextRange>();
            }

            var ranges = BuildProtectedRanges(doc, documentText);
            MergeRanges(ranges);
            return ranges;
        }

        /// <summary>
        /// Cooperative large-document variant. COM collections are enumerated
        /// in bounded batches on the Word STA thread, while text-only detection
        /// runs in the background.
        /// </summary>
        public static async Task<List<ProtectedTextRange>> GetProtectedRangesAsync(
            Document doc,
            string documentText,
            CancellationToken cancellationToken,
            ICollection<string> warnings = null,
            List<ProtectedTextRange> positionedFields = null,
            FormattingIndex equations = null)
        {
            if (doc == null)
            {
                return new List<ProtectedTextRange>();
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (positionedFields == null)
            {
                var content = doc.Content;
                positionedFields = new List<ProtectedTextRange>();
                documentText = await DocumentSnapshotBuilder.ReadPositionedTextAsync(doc, documentText,
                    content.Start, content.End, positionedFields, cancellationToken);
            }
            var diagnostics = warnings ?? new List<string>();
            int before = diagnostics.Count;
            List<ProtectedTextRange> ranges = await BuildProtectedRangesAsync(
                doc,
                documentText,
                cancellationToken,
                diagnostics, positionedFields, equations);
            cancellationToken.ThrowIfCancellationRequested();
            if (diagnostics.Count != before)
            {
                if (warnings == null) throw new InvalidOperationException("保护区识别不完整，已停止写入。");
                return ranges;
            }

            // Only complete, validated snapshots may be reused. Counts alone
            // cannot detect a field moving within the same document.
            return ranges;
        }

        public static string MaskProtectedText(string text, List<ProtectedTextRange> ranges)
        {
            return MaskProtectedText(text, ranges, 0);
        }

        public static string MaskProtectedText(string text, List<ProtectedTextRange> ranges, int contentStart)
        {
            if (string.IsNullOrEmpty(text) || ranges == null || ranges.Count == 0)
            {
                return text ?? string.Empty;
            }

            char[] chars = text.ToCharArray();
            foreach (ProtectedTextRange range in ranges)
            {
                int start = Math.Max(0, Math.Min(chars.Length, range.Start - contentStart));
                int end = Math.Max(start, Math.Min(chars.Length, range.End - contentStart));
                for (int i = start; i < end; i++)
                {
                    if (chars[i] != '\r' && chars[i] != '\n')
                    {
                        // A non-whitespace sentinel preserves coordinates while
                        // preventing regexes containing \s from bridging a
                        // protected formula, citation, DOI or references block.
                        chars[i] = '\u0001';
                    }
                }
            }

            return new string(chars);
        }

        public static async Task<ProtectedMarkerRefreshResult> RefreshProtectedMarkersAsync(
            Document doc,
            IReadOnlyList<ProtectedTextRange> protectedRanges,
            CancellationToken cancellationToken)
        {
            var result = new ProtectedMarkerRefreshResult();
            if (doc == null)
            {
                return result;
            }

            if (!ShouldMarkSkippedFormulaRegions() || protectedRanges == null) return result;
            result.RemovedCount = await ShadingManager.ClearModuleShadingAsync(doc, "protected", cancellationToken);
            const int markerBudget = 300;
            var sliceWatch = Stopwatch.StartNew();
            foreach (ProtectedTextRange protectedRange in protectedRanges)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsFormulaSource(protectedRange.Source))
                {
                    continue;
                }

                if (result.AppliedCount + result.FailedCount >= markerBudget)
                {
                    result.SuppressedCount++;
                    continue;
                }

                try
                {
                    Range range = doc.Range(protectedRange.Start, protectedRange.End);
                    if (!ShadingManager.CanMarkRange(range)) { result.SuppressedCount++; continue; }
                    string bookmark = CorrectionTracker.Instance.CreateBookmark(
                        doc,
                        Guid.NewGuid().ToString(),
                        range,
                        "protected",
                        true);
                    if (string.IsNullOrEmpty(bookmark))
                    {
                        result.FailedCount++;
                    }
                    else
                    {
                        ShadingManager.ApplyActiveShading(range, "protected", true);
                        result.AppliedCount++;
                    }
                }
                catch
                {
                    result.FailedCount++;
                }

                if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    await YieldToWordAsync(cancellationToken);
                    sliceWatch.Restart();
                }
            }

            return result;
        }

        private static bool IsFormulaSource(string source)
        {
            if (string.IsNullOrEmpty(source))
            {
                return false;
            }

            return source.Contains("latex") ||
                   source.Contains("omath") ||
                   source.Contains("mathtype") ||
                   source.Contains("formula");
        }

        private static void MergeRanges(List<ProtectedTextRange> ranges, CancellationToken token = default)
        {
            if (ranges.Count < 2) return;
            ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
            int used = 0;
            for (int i = 0; i < ranges.Count; i++)
            {
                if ((i & 255) == 0) token.ThrowIfCancellationRequested();
                var next = ranges[i];
                if (used == 0 || ranges[used - 1].End < next.Start)
                {
                    ranges[used++] = next;
                    continue;
                }
                var current = ranges[used - 1];
                current.End = Math.Max(current.End, next.End);
                // Source is a set of diagnostic kinds, not a log of every hit.
                if (current.Source != next.Source && !("+" + current.Source + "+").Contains("+" + next.Source + "+"))
                    current.Source += "+" + next.Source;
            }
            ranges.RemoveRange(used, ranges.Count - used);
        }

    }
}

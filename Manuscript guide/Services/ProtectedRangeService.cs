using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public sealed class ProtectedTextRange
    {
        public int Start { get; set; }
        public int End { get; set; }
        public string Source { get; set; }
    }

    public sealed class ProtectedMarkerRefreshResult
    {
        public int RemovedCount { get; set; }
        public int AppliedCount { get; set; }
        public int FailedCount { get; set; }
        public int SuppressedCount { get; set; }
    }

    public static class ProtectedRangeService
    {
        private const int UiSliceBudgetMilliseconds = 32;
        // Only cache pure text analysis. Word fields, equations and objects can
        // move without changing text, document length or collection counts.
        private static ConditionalWeakTable<object, TextEvidence> textEvidence =
            new ConditionalWeakTable<object, TextEvidence>();

        public static void InvalidateCache() =>
            Interlocked.Exchange(ref textEvidence, new ConditionalWeakTable<object, TextEvidence>());

        private static readonly string[] FormulaFieldMarkers =
        {
            "EQUATION.",
            "MATHTYPE",
            "MTEF",
            "OMATH"
        };

        private static readonly char[] ReferenceBreaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        private const string ReferenceInitials = "rRbBwWlL参引";
        private const string NumberSuffixes = ".．、)）";
        // Keep standalone bibliography titles in sync with SubmissionReferences
        // and SubmissionAuthorYear. Never accept a prefix of a sentence or TOC row.
        private static readonly Regex ReferencesHeadingRegex = new Regex(
            @"\A(?:references?|reference\s+list|bibliography|works\s+cited|literature\s+cited|references\s+cited|" +
            @"references\s+and\s+notes|参考文献|参考资料|引用文献|参考文献（references）|references\s+\(参考文献\))\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex LatexBlockRegex = new Regex(
            @"\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\]|\\begin\{(equation\*?|align\*?|gather\*?|multline\*?|eqnarray\*?|flalign\*?|alignat\*?|displaymath|subequations)\}[\s\S]*?\\end\{\1\}",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex LatexInlineRegex = new Regex(
            @"(?<!\\)\$[^\r\n$]{1,500}?(?<!\\)\$|\\\([^\r\n]{1,500}?\\\)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex CurrencySpanRegex = new Regex(
            @"^\$\d+(?:,\d{3})*(?:\.\d+)?\s+[A-Za-z][A-Za-z\s,;:\-]+\$$",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly string[] ReferenceBookmarkPrefixes =
        {
            "ZOTERO_BKM_",
            "ZOTERO_TEMP",
            "ZOTERO_BIBL",
            "MENDELEY_",
            "CSL_CITATION",
            "CSL_BIBLIOGRAPHY",
            "EN_CITE",
            "EN_REFLIST",
            "REFWORKS_",
            "READCUBE_",
            "PAPERS_",
            "JABREF_",
            "CITAVI_"
        };

        private static readonly string[] ReferenceControlMarkers =
        {
            "MENDELEY",
            "ZOTERO",
            "CSL_CITATION",
            "CSL_BIBLIOGRAPHY",
            "ENDNOTE",
            "REFWORKS",
            "CITAVI",
            "JABREF",
            "READCUBE",
            "PAPERPILE",
            "CITATION",
            "BIBLIOGRAPHY"
        };

        internal static bool IsReferenceBookmarkName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            string trimmed = name.TrimStart();
            foreach (string prefix in ReferenceBookmarkPrefixes)
            {
                if (trimmed.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        internal static bool IsProtectedContentControlMetadata(
            string tag,
            string title,
            bool lockContents,
            string controlTypeName,
            bool protectReferences,
            bool protectFormulae,
            out string source)
        {
            if (lockContents)
            {
                source = "locked-content-control";
                return true;
            }

            string combined = ((tag ?? string.Empty) + "\n" + (title ?? string.Empty)).ToUpperInvariant();
            string typeName = controlTypeName ?? string.Empty;

            if (protectFormulae &&
                (typeName.IndexOf("Equation", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 combined.Contains("EQUATION") ||
                 combined.Contains("FORMULA")))
            {
                source = "formula-content-control";
                return true;
            }

            if (protectReferences)
            {
                if (typeName.IndexOf("Bibliography", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    typeName.IndexOf("Citation", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    source = "citation-content-control";
                    return true;
                }
                foreach (string marker in ReferenceControlMarkers)
                {
                    if (combined.Contains(marker))
                    {
                        source = "citation-content-control";
                        return true;
                    }
                }
            }

            source = null;
            return false;
        }

        private static void TryCollectContentControlAndBookmarkRanges(
            Document doc,
            int contentStart,
            int contentEnd,
            bool protectReferences,
            bool protectFormulae,
            List<ProtectedTextRange> ranges)
        {
            try
            {
                var controls = doc.ContentControls;
                int controlCount = controls.Count;
                for (int i = 1; i <= controlCount; i++)
                {
                    var cc = controls[i];
                    if (IsProtectedContentControlMetadata(
                            cc.Tag,
                            cc.Title,
                            cc.LockContents,
                            cc.Type.ToString(),
                            protectReferences,
                            protectFormulae,
                            out string source))
                    {
                        var r = cc.Range;
                        if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                            r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                        {
                            ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = source });
                        }
                    }
                }
            }
            catch
            {
            }

            if (!protectReferences) return;
            try
            {
                var bookmarks = doc.Bookmarks;
                int bookmarkCount = bookmarks.Count;
                for (int i = 1; i <= bookmarkCount; i++)
                {
                    var bm = bookmarks[i];
                    if (!IsReferenceBookmarkName(bm.Name)) continue;
                    var r = bm.Range;
                    if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                        r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                    {
                        ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = "reference-bookmark" });
                    }
                }
            }
            catch
            {
            }
        }

        private static async Task CollectContentControlAndBookmarkRangesAsync(
            Document doc,
            int contentStart,
            int contentEnd,
            bool protectReferences,
            bool protectFormulae,
            List<ProtectedTextRange> ranges,
            CancellationToken cancellationToken,
            ICollection<string> warnings)
        {
            try
            {
                var controls = doc.ContentControls;
                int controlCount = controls.Count;
                Stopwatch sliceWatch = Stopwatch.StartNew();
                for (int i = 1; i <= controlCount; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var cc = controls[i];
                    if (IsProtectedContentControlMetadata(
                            cc.Tag,
                            cc.Title,
                            cc.LockContents,
                            cc.Type.ToString(),
                            protectReferences,
                            protectFormulae,
                            out string source))
                    {
                        var r = cc.Range;
                        if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                            r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                        {
                            ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = source });
                        }
                    }
                    if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                    {
                        await YieldToWordAsync(cancellationToken);
                        sliceWatch.Restart();
                    }
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                warnings?.Add("内容控件保护区索引未完整建立：" + ex.Message);
            }

            if (!protectReferences) return;
            try
            {
                var bookmarks = doc.Bookmarks;
                int bookmarkCount = bookmarks.Count;
                Stopwatch sliceWatch = Stopwatch.StartNew();
                for (int i = 1; i <= bookmarkCount; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var bm = bookmarks[i];
                    if (IsReferenceBookmarkName(bm.Name))
                    {
                        var r = bm.Range;
                        if (r != null && r.StoryType == WdStoryType.wdMainTextStory &&
                            r.Start >= contentStart && r.End > r.Start && r.End <= contentEnd)
                        {
                            ranges.Add(new ProtectedTextRange { Start = r.Start, End = r.End, Source = "reference-bookmark" });
                        }
                    }
                    if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                    {
                        await YieldToWordAsync(cancellationToken);
                        sliceWatch.Restart();
                    }
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                warnings?.Add("文献书签保护区索引未完整建立：" + ex.Message);
            }
        }

        internal static bool IsFormulaCode(string code)
        {
            if (ContainsAnyMarker(code, FormulaFieldMarkers)) return true;
            if (string.IsNullOrWhiteSpace(code)) return false;
            string trimmed = code.TrimStart();
            return trimmed.StartsWith("EQ ", StringComparison.OrdinalIgnoreCase) ||
                   trimmed.StartsWith("EQ\\", StringComparison.OrdinalIgnoreCase);
        }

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

        private sealed class TextEvidence
        {
            internal int Start;
            internal string Text;
            internal bool References, Formula;
            internal List<ProtectedTextRange> Ranges;
        }

        private static List<ProtectedTextRange> BuildProtectedRanges(Document doc, string documentText)
        {
            var ranges = new List<ProtectedTextRange>();
            bool references = IsReferenceProtectionEnabled(), formula = IsFormulaProtectionEnabled();
            var content = doc.Content;
            int origin = content.Start, end = content.End;
            var fields = doc.Fields;
            int count = fields.Count;
            if (count == 0)
                documentText = CheckedGap(documentText, end - origin);
            else
            {
                // Legacy synchronous callers have no positioned snapshot. Word's
                // visible string omits field instructions, so rebuild only the gaps.
                var buffer = new StringBuilder(end - origin);
                int cursor = origin;
                for (int i = 1; i <= count; i++)
                {
                    var field = fields[i];
                    var code = field.Code;
                    var result = field.Result;
                    int left = code.Start - 1;
                    int right = result == null ? code.End + 1 : result.End + 1;
                    if (left < cursor && right <= cursor) continue;
                    if (left < cursor || right <= left || right > end)
                        throw new InvalidOperationException("Word 域坐标无法核实。");
                    if (cursor < left) buffer.Append(CheckedGap(doc.Range(cursor, left).Text, left - cursor));
                    bool isFormula = formula && IsFormulaCode(code.Text);
                    if (result == null)
                    {
                        ranges.Add(new ProtectedTextRange { Start = left, End = right, Source = "field-code" });
                        buffer.Append('\u0001', right - left);
                    }
                    else if (references || isFormula || result.Fields.Count > 0)
                    {
                        ranges.Add(new ProtectedTextRange { Start = left, End = right, Source = isFormula ? "formula-field" : "word-field" });
                        buffer.Append('\u0001', right - left);
                    }
                    else
                    {
                        int resultStart = result.Start;
                        if (resultStart <= left || resultStart >= right)
                            throw new InvalidOperationException("Word 域结果坐标无法核实。");
                        ranges.Add(new ProtectedTextRange { Start = left, End = resultStart, Source = "field-code" });
                        ranges.Add(new ProtectedTextRange { Start = right - 1, End = right, Source = "field-end" });
                        buffer.Append('\u0001', resultStart - left);
                        buffer.Append(CheckedGap(result.Text, right - 1 - resultStart));
                        buffer.Append('\u0001');
                    }
                    cursor = right;
                }
                if (cursor < end) buffer.Append(CheckedGap(doc.Range(cursor, end).Text, end - cursor));
                documentText = buffer.ToString();
            }
            if (formula)
            {
                var equations = doc.OMaths;
                int total = equations.Count;
                for (int i = 1; i <= total; i++) AddRange(ranges, equations[i].Range, "word-omath");
                var shapes = doc.InlineShapes;
                total = shapes.Count;
                for (int i = 1; i <= total; i++)
                {
                    var shape = shapes[i];
                    if (IsMathTypeInlineShape(shape)) AddRange(ranges, shape.Range, "mathtype-object");
                }
            }
            TryCollectContentControlAndBookmarkRanges(doc, origin, end, references, formula, ranges);

            var evidence = textEvidence.GetValue(doc, _ => new TextEvidence());
            lock (evidence)
            {
                if (evidence.Text != documentText || evidence.Start != origin ||
                    evidence.References != references || evidence.Formula != formula)
                {
                    var matches = formula ? BuildLatexTextRanges(documentText, origin, CancellationToken.None) :
                        new List<ProtectedTextRange>();
                    if (references)
                    {
                        var section = FindReferencesSectionInText(documentText, origin, CancellationToken.None,
                            pos => IsPositionInWordTable(doc, pos));
                        if (section != null) matches.Add(section);
                    }
                    evidence.Text = documentText;
                    evidence.Start = origin;
                    evidence.References = references;
                    evidence.Formula = formula;
                    evidence.Ranges = matches;
                }
                // MergeRanges mutates its input. Never expose a cached range object.
                foreach (var match in evidence.Ranges)
                    ranges.Add(new ProtectedTextRange { Start = match.Start, End = match.End, Source = match.Source });
            }
            return ranges;
        }

        private static string CheckedGap(string text, int length)
        {
            string normalized = (text ?? string.Empty).Replace("\r\a", "\r");
            if (normalized.Length != length) throw new InvalidOperationException("Word 正文位置无法核实。");
            return normalized;
        }

        internal static async Task ReadNativeEquationsAsync(Document doc, int contentStart,
            List<ProtectedTextRange> protection, FormattingIndex index,
            CancellationToken token, ICollection<string> warnings, int? verifiedEnd = null)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                var items = doc.OMaths;
                int count = items.Count;
                int limit = verifiedEnd ?? doc.Content.End;
                var slice = Stopwatch.StartNew();
                for (int i = 1; i <= count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    Range range = items[i].Range;
                    int start = range.Start, end = range.End;
                    if (start < contentStart || end <= start || end > limit)
                        throw new InvalidOperationException("公式坐标已失效，请重新检查。");
                    protection?.Add(new ProtectedTextRange { Start = start, End = end, Source = "word-omath" });
                    index?.AddRange(start - contentStart, end - contentStart);
                    if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                    {
                        await YieldToWordAsync(token);
                        slice.Restart();
                    }
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                if (warnings == null) throw;
                warnings.Add("Word 公式索引未完整建立：" + ex.Message);
            }
            index?.SortAndMerge();
        }

        private static async Task<List<ProtectedTextRange>> BuildProtectedRangesAsync(
            Document doc,
            string documentText,
            CancellationToken cancellationToken,
            ICollection<string> warnings, List<ProtectedTextRange> positionedFields, FormattingIndex equations)
        {
            var ranges = positionedFields;
            bool protectReferences = IsReferenceProtectionEnabled();
            bool protectFormulae = IsFormulaProtectionEnabled();
            // Read both bounds from the same live main-story range. A failed
            // origin read must not silently move every protected span to zero.
            var content = doc.Content;
            int contentStart = content.Start, contentEnd = content.End;
            if (contentStart < 0 || contentEnd < contentStart || documentText == null ||
                documentText.Length != contentEnd - contentStart)
                throw new InvalidOperationException("Word 正文长度已变化，请重新检查。");

            if (protectFormulae || equations != null)
                await ReadNativeEquationsAsync(doc, contentStart, protectFormulae ? ranges : null,
                    equations, cancellationToken, warnings, contentEnd);

            if (protectFormulae)
            {
                try
                {
                    var items = doc.InlineShapes;
                    int count = items.Count;
                    Stopwatch sliceWatch = Stopwatch.StartNew();
                    for (int i = 1; i <= count; i++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        InlineShape shape = items[i];
                        if (IsMathTypeInlineShape(shape))
                        {
                            var range = shape.Range;
                            int start = range.Start;
                            int end = range.End;
                            if (start < contentStart || end <= start || end > contentEnd)
                                throw new InvalidOperationException("内嵌公式坐标无效。");
                            ranges.Add(new ProtectedTextRange { Start = start, End = end, Source = "mathtype-object" });
                        }

                        if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                        {
                            await YieldToWordAsync(cancellationToken);
                            sliceWatch.Restart();
                        }
                    }
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    warnings?.Add("MathType/内嵌对象保护区索引未完整建立：" + ex.Message);
                }
            }

            await CollectContentControlAndBookmarkRangesAsync(
                doc, contentStart, contentEnd, protectReferences, protectFormulae, ranges, cancellationToken, warnings);

            // One worker builds text-only providers; validate candidate reference
            // headings against Word tables on the owning STA to prevent table column
            // headers ("References" / "Reference") from blinding the rest of the paper.
            var candidates = protectReferences
                ? await Task.Run(() => FindReferenceHeadingOffsets(documentText, cancellationToken), cancellationToken)
                : null;
            ProtectedTextRange validatedRefSection = null;
            if (candidates != null && candidates.Count > 0)
            {
                foreach (int offset in candidates)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int docPos = contentStart + offset;
                    if (!IsPositionInWordTable(doc, docPos))
                    {
                        validatedRefSection = new ProtectedTextRange
                        {
                            Start = docPos,
                            End = contentStart + documentText.Length,
                            Source = "references-heading"
                        };
                        break;
                    }
                }
            }
            var notices = await Task.Run(() =>
            {
                if (validatedRefSection != null) ranges.Add(validatedRefSection);
                return CompleteTextProtection(ranges, documentText, contentStart,
                    protectFormulae, false, cancellationToken);
            }, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var notice in notices) warnings.Add(notice);
            return ranges;
        }

        internal static List<string> CompleteTextProtection(List<ProtectedTextRange> ranges,
            string text, int origin, bool formulae, bool references, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var notices = new List<string>();
            if (formulae)
            {
                try { ranges.AddRange(BuildLatexTextRanges(text, origin, token)); }
                catch (RegexMatchTimeoutException)
                {
                    Debug.WriteLine("LaTeX protection scan timed out; native formula ranges remain protected.");
                    notices.Add("LaTeX 保护区扫描超时，当前仅保留原生公式保护区。");
                }
            }
            if (references)
            {
                try
                {
                    var section = FindReferencesSectionInText(text, origin, token);
                    if (section != null) ranges.Add(section);
                }
                catch (RegexMatchTimeoutException)
                {
                    Debug.WriteLine("References heading scan timed out.");
                    notices.Add("参考文献标题扫描超时，参考文献区可能未完整排除。");
                }
            }
            token.ThrowIfCancellationRequested();
            MergeRanges(ranges, token);
            token.ThrowIfCancellationRequested();
            return notices;
        }

        internal static bool MayContainLatex(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            int first = text.IndexOf('$');
            return (first >= 0 && text.IndexOf('$', first + 1) >= 0) ||
                (text.IndexOf('\\') >= 0 && (text.IndexOf(@"\(", StringComparison.Ordinal) >= 0 ||
                    text.IndexOf(@"\[", StringComparison.Ordinal) >= 0 ||
                    text.IndexOf(@"\begin{", StringComparison.Ordinal) >= 0));
        }

        private static List<ProtectedTextRange> BuildLatexTextRanges(string documentText, int contentStart, CancellationToken token)
        {
            var ranges = new List<ProtectedTextRange>();
            if (!MayContainLatex(documentText))
            {
                return ranges;
            }

            var blockRanges = new List<(int Start, int End)>();
            foreach (Match match in LatexBlockRegex.Matches(documentText))
            {
                token.ThrowIfCancellationRequested();
                blockRanges.Add((match.Index, match.Index + match.Length));
                ranges.Add(new ProtectedTextRange
                {
                    Start = contentStart + match.Index,
                    End = contentStart + match.Index + match.Length,
                    Source = "latex-block"
                });
            }

            // Mask block-level LaTeX spans before scanning inline $...$ so the closing $
            // of one $$...$$ block can never pair with the opening $ of a later $$...$$ block.
            string inlineInput = documentText;
            if (blockRanges.Count > 0)
            {
                char[] masked = documentText.ToCharArray();
                foreach (var block in blockRanges)
                {
                    for (int i = block.Start; i < block.End; i++)
                    {
                        if (masked[i] != '\r' && masked[i] != '\n') masked[i] = '\u0001';
                    }
                }
                inlineInput = new string(masked);
            }

            foreach (Match match in LatexInlineRegex.Matches(inlineInput))
            {
                token.ThrowIfCancellationRequested();
                if (LooksLikeCurrencyPair(documentText, match.Index, match.Length))
                {
                    continue;
                }
                ranges.Add(new ProtectedTextRange
                {
                    Start = contentStart + match.Index,
                    End = contentStart + match.Index + match.Length,
                    Source = "latex-inline"
                });
            }

            return ranges;
        }

        private static bool LooksLikeCurrencyPair(string text, int index, int length)
        {
            if (length < 4 || text[index] != '$' || text[index + length - 1] != '$') return false;
            int after = index + length;
            if (after >= text.Length || !char.IsDigit(text[after])) return false;
            return CurrencySpanRegex.IsMatch(text.Substring(index, length));
        }

        private static bool IsPositionInWordTable(Document doc, int docPos)
        {
            if (doc == null) return false;
            try
            {
                var r = doc.Range(docPos, Math.Min(doc.Content.End, docPos + 1));
                object val = r.Information[WdInformation.wdWithInTable];
                return val != null && Convert.ToInt32(val) != 0;
            }
            catch
            {
                return false;
            }
        }

        private static List<int> FindReferenceHeadingOffsets(string documentText, CancellationToken token)
        {
            var offsets = new List<int>();
            if (string.IsNullOrEmpty(documentText)) return offsets;
            for (int start = 0; start < documentText.Length;)
            {
                token.ThrowIfCancellationRequested();
                DocumentScanContext.CheckCancellation();
                int next = documentText.IndexOfAny(ReferenceBreaks, start);
                int end = next < 0 ? documentText.Length : next;
                bool isTableCell = next >= 0 && documentText[next] == '\a';
                if (!isTableCell)
                {
                    bool heading = IsReferenceHeading(documentText, start, end);
                    if (!heading && next >= 0 && documentText[next] != '\r')
                    {
                        int first = SkipHeadingPrefix(documentText, start, end);
                        if (first < end && "wWlL".IndexOf(documentText[first]) >= 0)
                        {
                            int cursor = next + 1;
                            while (cursor < documentText.Length && documentText[cursor] != '\r' &&
                                char.IsWhiteSpace(documentText[cursor])) ++cursor;
                            int after = documentText.IndexOfAny(ReferenceBreaks, cursor);
                            heading = IsReferenceHeading(documentText, start, after < 0 ? documentText.Length : after);
                        }
                    }
                    if (heading) offsets.Add(start);
                }
                start = end + 1;
            }
            return offsets;
        }

        private static int SkipHeadingPrefix(string text, int start, int end)
        {
            while (start < end && char.IsWhiteSpace(text[start])) ++start;
            int number = start;
            while (start < end && text[start] >= '0' && text[start] <= '9') ++start;
            if (number != start)
            {
                if (start < end && NumberSuffixes.IndexOf(text[start]) >= 0) ++start;
                while (start < end && char.IsWhiteSpace(text[start])) ++start;
            }
            return start;
        }

        // A replacement may be just the number, punctuation or part of a word.
        // Only rule it out when no surrounding text could make a valid heading.
        internal static bool CouldCompleteReferenceHeading(string fragment)
        {
            if (fragment.IndexOfAny(ReferenceBreaks) >= 0) return true;
            int first = 0;
            while (first < fragment.Length && char.IsWhiteSpace(fragment[first])) ++first;
            if (first < fragment.Length && fragment[first] >= '0' && fragment[first] <= '9')
            {
                first = SkipHeadingPrefix(fragment, first, fragment.Length);
                if (first < fragment.Length && ReferenceInitials.IndexOf(fragment[first]) < 0) return false;
            }
            for (int i = first; i < fragment.Length; ++i)
            {
                char c = fragment[i];
                if (!char.IsLetter(c) && !char.IsWhiteSpace(c) &&
                    NumberSuffixes.IndexOf(c) < 0 && ":：(（".IndexOf(c) < 0) return false;
            }
            return true;
        }

        private static bool IsReferenceHeading(string text, int start, int end)
        {
            int first = SkipHeadingPrefix(text, start, end);
            if (first == end || ReferenceInitials.IndexOf(text[first]) < 0) return false;
            while (end > first && char.IsWhiteSpace(text[end - 1])) --end;
            while (end > first && (text[end - 1] == ':' || text[end - 1] == '：')) --end;
            while (end > first && char.IsWhiteSpace(text[end - 1])) --end;
            // Anchor both ends of this region without copying whole paragraphs.
            return ReferencesHeadingRegex.Match(text, first, end - first).Success;
        }

        internal static ProtectedTextRange FindReferencesSectionInText(string documentText, int contentStart, CancellationToken token) =>
            FindReferencesSectionInText(documentText, contentStart, token, null);

        internal static ProtectedTextRange FindReferencesSectionInText(string documentText, int contentStart, CancellationToken token, Func<int, bool> isInTable)
        {
            if (string.IsNullOrEmpty(documentText)) return null;
            foreach (int start in FindReferenceHeadingOffsets(documentText, token))
            {
                if (isInTable != null && isInTable(contentStart + start)) continue;
                return new ProtectedTextRange
                {
                    Start = contentStart + start,
                    End = contentStart + documentText.Length,
                    Source = "references-heading"
                };
            }
            return null;
        }

        private static readonly Regex AbstractHeadingRegex = new Regex(
            @"\A(?:[0-9一二三四五六七八九十]+[.．、)\s]+)?(?:abstract|摘[ \t\u3000]*要)(?:\s*[:：]\s*(?<inline>.+))?\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex KeywordsLineRegex = new Regex(
            @"\A(?:key\s*words?|关键词|关键字)(?:\s*[:：]|$)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex SectionBoundaryHeadingRegex = new Regex(
            @"\A(?:[0-9IVXivx]+[.．、)\s]+|[一二三四五六七八九十]+[、.．\s]+)?(?:introduction|background|results?(?:\s+and\s+discussion)?|materials?\s+and\s+methods?|methods?|experimental(?:\s+section)?|discussion|conclusions?|references?|摘[ \t\u3000]*要|abstract|引[ \t\u3000]*言|前[ \t\u3000]*言|绪[ \t\u3000]*论|材料与方法|实验部分|实验方法|结果与讨论|结[ \t\u3000]*果|讨[ \t\u3000]*论|结[ \t\u3000]*论|参考文献)\s*[:：]?\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        internal static List<(int Start, int End)> FindAbstractSpans(string text)
        {
            var spans = new List<(int Start, int End)>();
            if (string.IsNullOrEmpty(text)) return spans;

            int pos = 0;
            while (pos < text.Length)
            {
                int lineEnd = text.IndexOfAny(ReferenceBreaks, pos);
                int stop = lineEnd < 0 ? text.Length : lineEnd;
                int trimStart = pos;
                while (trimStart < stop && char.IsWhiteSpace(text[trimStart])) trimStart++;
                int trimEnd = stop;
                while (trimEnd > trimStart && char.IsWhiteSpace(text[trimEnd - 1])) trimEnd--;

                if (trimEnd > trimStart && trimEnd - trimStart <= 1200)
                {
                    var heading = AbstractHeadingRegex.Match(text, trimStart, trimEnd - trimStart);
                    if (heading.Success)
                    {
                        var inline = heading.Groups["inline"];
                        int spanStart = inline.Success ? inline.Index : (lineEnd < 0 ? text.Length : lineEnd + 1);
                        int scanPos = lineEnd < 0 ? text.Length : lineEnd + 1;
                        int spanEnd = -1;
                        bool foundBoundary = false;

                        while (scanPos < text.Length && scanPos - spanStart <= 6000)
                        {
                            int nextEnd = text.IndexOfAny(ReferenceBreaks, scanPos);
                            int nextStop = nextEnd < 0 ? text.Length : nextEnd;
                            int s = scanPos;
                            while (s < nextStop && char.IsWhiteSpace(text[s])) s++;
                            int e = nextStop;
                            while (e > s && char.IsWhiteSpace(text[e - 1])) e--;

                            if (e > s)
                            {
                                int len = e - s;
                                if (len <= 160 && KeywordsLineRegex.IsMatch(text.Substring(s, len)))
                                {
                                    spanEnd = scanPos;
                                    foundBoundary = true;
                                    break;
                                }
                                if (len <= 80 && SectionBoundaryHeadingRegex.IsMatch(text.Substring(s, len)))
                                {
                                    spanEnd = scanPos;
                                    foundBoundary = true;
                                    break;
                                }
                            }
                            if (nextEnd < 0) break;
                            scanPos = nextEnd + 1;
                        }

                        if (foundBoundary && spanEnd > spanStart)
                        {
                            spans.Add((spanStart, spanEnd));
                            pos = spanEnd;
                            continue;
                        }
                    }
                }

                if (lineEnd < 0) break;
                pos = lineEnd + 1;
            }
            return spans;
        }

        private static async Task YieldToWordAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await System.Windows.Threading.Dispatcher.Yield(
                System.Windows.Threading.DispatcherPriority.Background);
            cancellationToken.ThrowIfCancellationRequested();
        }

        private static bool IsMathTypeInlineShape(InlineShape shape)
        {
            var type = shape.Type;
            if (type != WdInlineShapeType.wdInlineShapeEmbeddedOLEObject &&
                type != WdInlineShapeType.wdInlineShapeLinkedOLEObject) return false;
            // Ordinary figures have no OLE metadata. If an embedded object
            // cannot be identified, protect its position conservatively.
            try
            {
                var ole = shape.OLEFormat;
                string progId = ole?.ProgID;
                if (string.IsNullOrEmpty(progId)) return true;
                string normalized = progId.ToUpperInvariant();
                return normalized.Contains("MATHTYPE") || normalized.Contains("EQUATION.") ||
                    normalized.Contains("MTEF") || normalized.Contains("MT");
            }
            catch { return true; }
        }

        private static bool ContainsAnyMarker(string fieldCode, string[] markers)
        {
            if (string.IsNullOrEmpty(fieldCode))
            {
                return false;
            }

            string normalized = fieldCode.ToUpperInvariant();
            foreach (string marker in markers)
            {
                if (normalized.Contains(marker))
                {
                    return true;
                }
            }

            return false;
        }

        private static void AddRange(List<ProtectedTextRange> ranges, Range range, string source)
        {
            int start = range.Start, end = range.End;
            if (start < 0 || end <= start) throw new InvalidOperationException("Word 对象位置无法核实。");
            ranges.Add(new ProtectedTextRange { Start = start, End = end, Source = source });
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

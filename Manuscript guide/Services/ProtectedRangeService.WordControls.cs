using System;
using System.Collections.Generic;
using System.Diagnostics;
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
        private static readonly string[] FormulaFieldMarkers =
        {
            "EQUATION.",
            "MATHTYPE",
            "MTEF",
            "OMATH"
        };

        internal static bool IsFormulaCode(string code)
        {
            if (ContainsAnyMarker(code, FormulaFieldMarkers)) return true;
            if (string.IsNullOrWhiteSpace(code)) return false;
            string trimmed = code.TrimStart();
            return trimmed.StartsWith("EQ ", StringComparison.OrdinalIgnoreCase) ||
                   trimmed.StartsWith("EQ\\", StringComparison.OrdinalIgnoreCase);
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
    }
}

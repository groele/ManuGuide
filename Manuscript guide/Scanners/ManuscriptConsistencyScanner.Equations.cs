using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;


namespace Manuscript_guide.Scanners
{
    public sealed partial class ManuscriptConsistencyScanner
    {
        private static readonly Regex DisplayEquationTagRegex = new Regex(
            @"\([ \t\u00A0]*(?<id>(?:S-?)?[1-9][0-9]{0,2})[ \t\u00A0]*\)[ \t\u00A0\u3000]*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex EquationCiteRegex = new Regex(
            @"(?:(?<![A-Za-z0-9_])(?<label>Equations?|Eqs?\.?)|(?<cn>公式|式))" + Space + @"{0,4}" +
            @"(?<paren>\()?" + Space + @"{0,2}(?<id>(?:S-?)?[1-9][0-9]{0,2})(?(paren)" + Space + @"{0,2}\)|(?![A-Za-z0-9_]|[.．][0-9]))" +
            @"(?:" + Space + @"{0,4}" + Separator + Space + @"{0,4}(?<op>\()?(?<id>(?:S-?)?[1-9][0-9]{0,2})(?(op)\)|(?![A-Za-z0-9_]|[.．][0-9]))){0,16}",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly char[] EquationMathHints = { '\t', '\u0001', '=', '≈', '≠', '≤', '≥', '∝', '→', '⇌', '±', '+', '−' };

        private static bool LooksLikeDisplayEquationLine(string text, int lineStart, int tagStart)
        {
            if (tagStart <= lineStart) return false;
            int mathIdx = text.LastIndexOfAny(EquationMathHints, tagStart - 1, tagStart - lineStart);
            if (mathIdx < 0) return false;
            // Require trailing segment after last math marker to stay short (avoid prose sentences ending in "(1)").
            int asciiWords = 0;
            bool inWord = false;
            for (int i = mathIdx + 1; i < tagStart; i++)
            {
                char c = text[i];
                if (IsLatin(c))
                {
                    if (!inWord) { asciiWords++; inWord = true; }
                }
                else inWord = false;
            }
            return asciiWords <= 8;
        }

        internal static Series[] ReadEquationSeries(string text, System.Threading.CancellationToken token)
        {
            var groups = new[] { new Series(), new Series() };
            if (string.IsNullOrEmpty(text)) return groups;
            int end = ProtectedRangeService.FindReferencesSectionInText(text, 0, token)?.Start ?? text.Length;
            IndexEquations(text, 0, end, groups, false, null, token);
            return groups;
        }

        private static void IndexEquations(
            string text,
            int rangeStart,
            int rangeEnd,
            Series[] groups,
            bool evidenceOnly,
            Action<int, Marker> onDuplicate,
            System.Threading.CancellationToken token)
        {
            // 1. Display equation tags at end of lines
            int pos = rangeStart;
            while (pos < rangeEnd)
            {
                token.ThrowIfCancellationRequested();
                int lineEnd = text.IndexOfAny(LineEnds, pos, rangeEnd - pos);
                int stop = lineEnd < 0 ? rangeEnd : lineEnd;
                if (stop > pos)
                {
                    int tailStart = Math.Max(pos, stop - 24);
                    var tagMatch = DisplayEquationTagRegex.Match(text, tailStart, stop - tailStart);
                    if (tagMatch.Success && LooksLikeDisplayEquationLine(text, pos, tagMatch.Index))
                    {
                        var idGroup = tagMatch.Groups["id"];
                        int num = ParseSeriesNumber(idGroup.Value, out bool isSupp);
                        var group = groups[isSupp ? 1 : 0];
                        if (evidenceOnly)
                        {
                            group.VisibleCaptions.Add(num);
                        }
                        else
                        {
                            var marker = new Marker { Start = tagMatch.Index, Length = tagMatch.Length, Number = num };
                            if (group.Captions.ContainsKey(num))
                            {
                                group.Duplicates.Add(marker);
                                onDuplicate?.Invoke(isSupp ? 1 : 0, marker);
                            }
                            else
                            {
                                group.Captions.Add(num, marker);
                                group.OrderedCaptions.Add(marker);
                            }
                        }
                    }
                }
                if (lineEnd < 0) break;
                pos = lineEnd + 1;
            }

            // 2. Body equation references
            for (var match = EquationCiteRegex.Match(text, rangeStart, rangeEnd - rangeStart); match.Success; match = match.NextMatch())
            {
                token.ThrowIfCancellationRequested();
                var ids = match.Groups["id"].Captures;
                var seps = match.Groups["sep"].Captures;
                int previous = 0;
                bool supplement = false;
                for (int i = 0; i < ids.Count; i++)
                {
                    var id = ids[i];
                    int num = ParseSeriesNumber(id.Value, out bool explicitS);
                    if (explicitS) { supplement = true; previous = 0; }
                    var group = groups[supplement ? 1 : 0];
                    int from = num;
                    if (previous != 0 && i - 1 < seps.Count && "–—-至到tT".IndexOf(seps[i - 1].Value[0]) >= 0)
                    {
                        if (num > previous && num - previous <= 30) from = previous + 1;
                        else group.AmbiguousRange = true;
                    }
                    for (int n = from; n <= num; n++)
                    {
                        if (evidenceOnly) group.VisibleReferences.Add(n);
                        else if (!group.References.ContainsKey(n))
                        {
                            int start = i == 0 || n != num ? match.Index : id.Index;
                            var refMarker = new Marker { Start = start, Length = id.Index + id.Length - start, Number = n };
                            group.References.Add(n, refMarker);
                            group.OrderedReferences.Add(refMarker);
                        }
                    }
                    previous = num;
                }
            }
        }

        private static void CheckEquationNumbering(string text, DocumentSnapshot snapshot, Action<string, Marker, string> report)
        {
            var token = DocumentScanContext.CurrentToken;
            var groups = new[] { new Series(), new Series() };
            var dupReports = new List<(int Series, Marker Marker)>();
            var styleBuckets = new Dictionary<string, List<Marker>>(StringComparer.Ordinal);
            var styleOrder = new List<string>();

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end <= start) continue;

                IndexEquations(text, start, end, groups, false, (s, m) => dupReports.Add((s, m)), token);

                // Track mid-sentence English equation reference style: "Eq. (1)" vs "Eq. 1" vs "Equation (1)"
                for (var m = EquationCiteRegex.Match(text, start, end - start); m.Success; m = m.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    if (!m.Groups["label"].Success) continue;
                    string label = m.Groups["label"].Value;
                    bool isPlural = label.StartsWith("Eqs", StringComparison.Ordinal) || label.StartsWith("Equations", StringComparison.Ordinal);
                    if (isPlural) continue;
                    if (IsSentenceInitial(text, m.Groups["label"].Index) && label == "Equation") continue;
                    string styleKey = label + (m.Groups["paren"].Success ? " (n)" : " n");
                    if (!styleBuckets.TryGetValue(styleKey, out var list))
                    {
                        list = new List<Marker>();
                        styleBuckets[styleKey] = list;
                        styleOrder.Add(styleKey);
                    }
                    list.Add(new Marker { Start = m.Index, Length = m.Length });
                }
            }

            if (snapshot != null && !string.IsNullOrEmpty(snapshot.SourceText) &&
                text.IndexOf('\u0001') >= 0 && snapshot.SourceText != text)
            {
                int refEnd = ProtectedRangeService.FindReferencesSectionInText(snapshot.SourceText, 0, token)?.Start ?? snapshot.SourceText.Length;
                IndexEquations(snapshot.SourceText, 0, refEnd, groups, true, null, token);
            }

            foreach (var dup in dupReports)
            {
                string prefix = dup.Series == 1 ? "S" : "";
                report("equation_numbering", dup.Marker, $"独立公式编号 ({prefix}{dup.Marker.Number}) 重复出现，请核对公式序号。");
            }

            for (int s = 0; s < groups.Length; s++)
            {
                var group = groups[s];
                string prefix = s == 1 ? "S" : "";
                int last = 0;
                foreach (var eq in group.OrderedCaptions)
                {
                    token.ThrowIfCancellationRequested();
                    if (last > 0)
                    {
                        if (eq.Number < last)
                            report("equation_numbering", eq, $"公式编号倒序：上一个为 ({prefix}{last})，当前为 ({prefix}{eq.Number})。");
                        else if (eq.Number > last + 1 && !group.Captions.ContainsKey(eq.Number - 1) && !group.VisibleCaptions.Contains(eq.Number - 1))
                            report("equation_numbering", eq, $"公式编号从 ({prefix}{last}) 跳至 ({prefix}{eq.Number})，疑似漏编公式序号。");
                    }
                    last = eq.Number;
                }

                if (group.Captions.Count > 0)
                {
                    foreach (var pair in group.References)
                    {
                        token.ThrowIfCancellationRequested();
                        if (!group.Captions.ContainsKey(pair.Key) && !group.VisibleCaptions.Contains(pair.Key))
                            report("equation_numbering", pair.Value, $"正文引用了公式 ({prefix}{pair.Key})，但未在文中识别到对应公式编号。");
                    }
                }
            }

            ReportMajorityMismatch("equation_numbering", styleBuckets, styleOrder, report,
                (pref, prefCount, varName, varCount) =>
                    $"全文句中公式引用写法混用：主要为 “{pref}”（{prefCount} 处），此处为 “{varName}”（{varCount} 处），建议统一。");
        }
    }
}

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
        private const string Panel = @"(?:[a-z]|\([a-z]\))";
        private const string Number = @"(?<id>(?:S-?)?[1-9][0-9]{0,2})(?<panel>" + Panel + "(?:[–—-]" + Panel +
            @")?)?(?![a-z0-9_]|[.．][0-9])";
        private const string Separator = @"(?<sep>[–—\-至到]|[,，、](?:" + Space + @"{1,4}and)?|and|to|和|与|及|&)";
        private const string EnglishSuppPrefix =
            @"(?<supp>Supplementary|Supplemental|Supp\.?|Supporting(?:" + Space + @"{1,4}(?:Information|Info\.?))?|S\.?I\.?|(?<ext>Extended" + Space + @"{1,4}Data)|Appendix)";
        private const string ChineseSuppPrefix =
            @"(?<supp>补充(?:材料|信息|资料)?|支撑(?:材料|信息)?|支持信息|附录|附)";
        private static readonly Regex Labels = new Regex(
            @"(?:(?<![a-z0-9_])(?:" + EnglishSuppPrefix + Space + @"{1,8})?" +
            @"(?:Fig(?:ure)?(?<plural>s)?\.?|(?<table>Table)(?<plural>s)?)|(?<cn>" + ChineseSuppPrefix + @"?(?:图|(?<table>表))))" +
            Space + @"{0,8}" + Number + @"(?:" + Space + @"{0,8}" + Separator + Space + @"{0,8}" + Number + @"){0,32}",
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex ChineseSentence = new Regex(
            @"\G(?:所|中|是|为|显示|展示|给出|示出|说明|表明|呈现|比较|列出|汇总|描述|反映|对应|包含|提供|可|分别|还|与|和|及|的|则)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static Series[] CreateSeriesArray() =>
            new[] { new Series(), new Series(), new Series(), new Series(), new Series(), new Series() };

        private static string FormatSeriesNumber(int seriesIndex, int number)
        {
            if (seriesIndex == 2 || seriesIndex == 3) return "S" + number;
            if (seriesIndex == 4 || seriesIndex == 5) return "Extended Data " + number;
            return number.ToString(CultureInfo.InvariantCulture);
        }

        private static string FormatFigureLabel(int seriesIndex, int number)
        {
            if (seriesIndex == 2) return "Fig. S" + number;
            if (seriesIndex == 4) return "Extended Data Fig. " + number;
            return "Fig. " + number;
        }

        private static int ResolveSeriesIndex(bool isTable, bool supplement, bool isExtended) =>
            (isTable ? 1 : 0) + (isExtended ? 4 : (supplement ? 2 : 0));

        private static int ParseSeriesNumber(string token, out bool explicitS)
        {
            explicitS = token[0] == 'S' || token[0] == 's';
            string digits = explicitS ? token.Substring(1).TrimStart('-') : token;
            return int.Parse(digits, CultureInfo.InvariantCulture);
        }

        private static bool NeedsEvidence(Series group, bool missing, bool uncited, bool order, bool citationGap = false)
        {
            if (citationGap && group.References.Count >= 2) return true;
            if (group.Captions.Count == 0) return false;
            if (missing)
                foreach (int n in group.References.Keys)
                    if (!group.Captions.ContainsKey(n)) return true;
            int last = 0;
            foreach (var caption in group.OrderedCaptions)
            {
                if (uncited && group.References.Count > 0 && !group.References.ContainsKey(caption.Number)) return true;
                if (order && last > 0 && caption.Number > last + 1) return true;
                last = caption.Number;
            }
            return false;
        }

        private static IEnumerable<Match> VisibleMatches(DocumentSnapshot snapshot)
        {
            string text = snapshot.SourceText;
            int end = text.Length;
            foreach (var range in snapshot.ProtectedRanges.Ranges)
            {
                DocumentScanContext.CheckCancellation();
                if (range.Source?.Contains("references-heading") != true) continue;
                // Visible text and Word coordinates differ. Reuse the heading matcher only
                // on ambiguous manuscripts with fields AND a known bibliography.
                var section = ProtectedRangeService.FindReferencesSectionInText(text, 0, System.Threading.CancellationToken.None);
                if (section == null) yield break;
                end = section.Start;
                break;
            }
            for (var match = Labels.Match(text, 0, end); match.Success; match = match.NextMatch())
            {
                DocumentScanContext.CheckCancellation();
                yield return match;
            }
        }

        // The inventory is read-only, so it can use the visible results of SEQ and REF
        // fields directly. The editable scan above still respects protected spans.
        internal static Series[] ReadCaptionSeries(string text, System.Threading.CancellationToken token,
            ISet<int> captionStarts = null)
        {
            token.ThrowIfCancellationRequested();
            int end = ProtectedRangeService.FindReferencesSectionInText(text, 0, token)?.Start ?? text.Length;
            IEnumerable<Match> Matches()
            {
                for (var match = Labels.Match(text, 0, end); match.Success; match = match.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    yield return match;
                }
                // Many journals put the legends after the bibliography. Only
                // resume after an explicit caption heading, never inside a title.
                for (int line = end; line < text.Length;)
                {
                    token.ThrowIfCancellationRequested();
                    int stop = text.IndexOfAny(LineEnds, line);
                    if (stop < 0) break;
                    if (stop - line <= 100 && SubmissionLength.IsCaptionHeading(
                        SubmissionSections.HeadingKey(text.Substring(line, stop - line))))
                    {
                        for (var match = Labels.Match(text, stop + 1); match.Success; match = match.NextMatch())
                        {
                            token.ThrowIfCancellationRequested();
                            yield return match;
                        }
                        break;
                    }
                    line = stop + 1;
                }
            }
            var groups = CreateSeriesArray();
            Index(text, Matches(), groups, false, null, captionStarts);
            return groups;
        }

        private static void Index(string text, IEnumerable<Match> matches, Series[] groups,
            bool evidenceOnly, Action<Marker> repeated, ISet<int> captionStarts = null)
        {
            int skipTo = 0;
            foreach (Match match in matches)
            {
                if (match.Index < skipTo) continue;
                var ids = match.Groups["id"].Captures;
                var separators = match.Groups["sep"].Captures;
                bool chinese = match.Groups["cn"].Success;
                bool caption = ids.Count == 1 && !match.Groups["panel"].Success &&
                    !match.Groups["plural"].Success && IsCaption(text, match, chinese);
                if (caption)
                {
                    captionStarts?.Add(match.Index);
                    // A reference in another figure's legend is not evidence of a body citation.
                    int end = text.IndexOfAny(LineEnds, match.Index + match.Length);
                    skipTo = end < 0 ? text.Length : end;
                }

                bool supplement = match.Groups["supp"].Success;
                bool isExtended = match.Groups["ext"].Success;
                int previous = 0;
                for (int i = 0; i < ids.Count; i++)
                {
                    var id = ids[i];
                    int number = ParseSeriesNumber(id.Value, out bool explicitS);
                    if (explicitS && !supplement) { supplement = true; previous = 0; }
                    var group = groups[ResolveSeriesIndex(match.Groups["table"].Success, supplement, isExtended)];
                    if (caption)
                    {
                        if (evidenceOnly) { group.VisibleCaptions.Add(number); continue; }
                        var marker = new Marker { Start = match.Index, Length = match.Length, Number = number };
                        // A bilingual caption pair with the same number counts only once.
                        if (!group.Languages.Add(number * 2 + (chinese ? 1 : 0)))
                        {
                            if (repeated == null) group.Duplicates.Add(marker);
                            else repeated(marker);
                        }
                        if (!group.Captions.ContainsKey(number))
                        {
                            group.Captions.Add(number, marker);
                            group.OrderedCaptions.Add(marker);
                        }
                        continue;
                    }

                    // In "Fig. 1, 300 K was reached", 300 is not another figure.
                    // A lone comma after a singular English label is ambiguous: allow
                    // the number to explain a citation but never report a missing caption.
                    if (i == 1 && ids.Count == 2 && !chinese && !match.Groups["plural"].Success &&
                        separators[0].Value == ",")
                    {
                        group.VisibleReferences.Add(number);
                        continue;
                    }

                    int from = number;
                    if (previous != 0 && "–—-至到tT".IndexOf(separators[i - 1].Value[0]) >= 0)
                    {
                        if (number > previous && number - previous <= 50) from = previous + 1;
                        else group.AmbiguousRange = true;
                    }
                    for (int n = from; n <= number; n++)
                    {
                        if (evidenceOnly) { group.VisibleReferences.Add(n); continue; }
                        if (group.References.ContainsKey(n)) continue;
                        int start = i == 0 || n != number ? match.Index : id.Index;
                        var refMarker = new Marker
                        {
                            Start = start, Length = id.Index + id.Length - start, Number = n
                        };
                        group.References.Add(n, refMarker);
                        group.OrderedReferences.Add(refMarker);
                    }
                    previous = number;
                }
            }
        }

        private static bool IsCaption(string text, Match match, bool chinese)
        {
            int before = match.Index - 1;
            while (before >= 0 && IsSpace(text[before])) before--;
            if (before >= 0 && Array.IndexOf(LineEnds, text[before]) < 0) return false;
            int after = match.Index + match.Length;
            int next = after;
            while (next < text.Length && IsSpace(text[next])) next++;
            if (next == text.Length || Array.IndexOf(LineEnds, text[next]) >= 0) return true;
            char c = text[next];
            if (".．。:：|｜—–".IndexOf(c) >= 0) return true;
            // A sentence beginning with “图 1 显示…” or “Figure 1 shows…” is a reference.
            // Otherwise allow an unpunctuated Chinese title after a separating space.
            return chinese && next > after && !ChineseSentence.IsMatch(text, next) &&
                ((c >= '\u4e00' && c <= '\u9fff') || char.IsUpper(c));
        }
    }
}

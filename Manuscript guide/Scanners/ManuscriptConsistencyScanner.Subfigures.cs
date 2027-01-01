using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Manuscript_guide.Services;

namespace Manuscript_guide.Scanners
{
    public sealed partial class ManuscriptConsistencyScanner
    {
        private const string PanelItem = @"(?:\([A-Za-z]\)|[A-Za-z](?![A-Za-z0-9_]))";

        private static readonly Regex SubfigureCitationRegex = new Regex(
            @"(?:(?<![a-z0-9_])(?:" + EnglishSuppPrefix + Space + @"{1,8})?Fig(?:ure)?s?\.?|(?<cn>" + ChineseSuppPrefix + @"?图))" +
            Space + @"{0,8}(?<id>(?:S-?)?[1-9][0-9]{0,2})" +
            @"(?<panels>(?:" + Space + @"{0,2}\([A-Za-z]\)(?:" + Space + @"*(?:[–—\-,，、]|and|和|与|及)" + Space + @"*\([A-Za-z]\))*|" +
            Space + @"{0,2}\([A-Za-z](?:" + Space + @"*[–—\-,，、]" + Space + @"*[A-Za-z])*\)|" +
            @"[A-Za-z](?![A-Za-z0-9_])(?:" + Space + @"*(?:[–—\-,，、]|(?<=" + Space + @")and|和|与|及)" + Space + @"*" + PanelItem + @")*))",
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex PanelRangeRegex = new Regex(
            @"\(?(?<from>[A-Za-z])\)?" + Space + @"*[–—\-]" + Space + @"*\(?(?<to>[A-Za-z])\)?",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex SinglePanelTokenRegex = new Regex(
            @"(?<![A-Za-z])(?:\((?<p>[A-Za-z])\)|(?<p>[A-Za-z]))(?![A-Za-z])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex CaptionPanelRegex = new Regex(
            @"(?<![A-Za-z0-9])(?:\((?<p>[A-Za-z])\)|(?<p>[A-Za-z])\))(?=\s|[\u4e00-\u9fffA-Za-z])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private sealed class FigurePanelState
        {
            public readonly HashSet<char> CitedPanels = new HashSet<char>();
            public readonly Dictionary<char, Marker> FirstCiteMarker = new Dictionary<char, Marker>();
            public readonly HashSet<char> CaptionPanels = new HashSet<char>();
            public readonly List<char> OrderedCaptionPanels = new List<char>();
            public Marker CaptionMarker;
        }

        private static List<char> ExpandPanelTokens(string rawPanels)
        {
            var result = new List<char>();
            if (string.IsNullOrEmpty(rawPanels)) return result;

            var consumed = new bool[rawPanels.Length];
            foreach (Match range in PanelRangeRegex.Matches(rawPanels))
            {
                char from = char.ToLowerInvariant(range.Groups["from"].Value[0]);
                char to = char.ToLowerInvariant(range.Groups["to"].Value[0]);
                if (from >= 'a' && to <= 'z' && to > from && to - from <= 15)
                {
                    for (char c = from; c <= to; c++) result.Add(c);
                    for (int k = range.Index; k < range.Index + range.Length; k++) consumed[k] = true;
                }
            }

            foreach (Match tok in SinglePanelTokenRegex.Matches(rawPanels))
            {
                if (consumed[tok.Index]) continue;
                char p = char.ToLowerInvariant(tok.Groups["p"].Value[0]);
                if (p >= 'a' && p <= 'z') result.Add(p);
            }
            return result;
        }

        internal enum PanelStatus { Complete, Uncited, MissingInCaption, MissingInSequence }

        internal sealed class SubfigurePanelEntry
        {
            public char Label { get; set; }
            public PanelStatus Status { get; set; }
            public string CiteTarget { get; set; }
            public string Reason { get; set; }
        }

        internal sealed class SubfigureOverview
        {
            public int SeriesIndex { get; set; }
            public int Number { get; set; }
            public bool HasCaptionPanels { get; set; }
            public List<char> CaptionPanels { get; } = new List<char>();
            public List<char> CitedPanels { get; } = new List<char>();
            public List<char> MissingCaptionPanels { get; } = new List<char>();
            public List<char> MissingBodyPanels { get; } = new List<char>();
            public List<char> UncitedCaptionPanels { get; } = new List<char>();
            public List<char> UndefinedCitedPanels { get; } = new List<char>();
            public List<SubfigurePanelEntry> Entries { get; } = new List<SubfigurePanelEntry>();
            public Marker CaptionMarker { get; set; }
            public Marker FirstCiteMarker { get; set; }
            public Dictionary<char, Marker> PanelCiteMarkers { get; } = new Dictionary<char, Marker>();
            public bool HasIssue =>
                MissingCaptionPanels.Count > 0 || MissingBodyPanels.Count > 0 ||
                UncitedCaptionPanels.Count > 0 || UndefinedCitedPanels.Count > 0;
        }

        private static Dictionary<(int Series, int Number), FigurePanelState> CollectFigurePanelStates(
            string text, IEnumerable<(int Start, int End)> regions, Action checkCancellation)
        {
            var states = new Dictionary<(int Series, int Number), FigurePanelState>();
            FigurePanelState GetState(int series, int number)
            {
                var key = (series, number);
                if (!states.TryGetValue(key, out var state))
                {
                    state = new FigurePanelState();
                    states[key] = state;
                }
                return state;
            }

            foreach (var region in regions)
            {
                checkCancellation();
                int start = Math.Max(0, region.Start);
                int regionEnd = Math.Min(text.Length, region.End);
                if (regionEnd - start < 5) continue;

                // 1. Collect body subfigure citations
                for (var match = SubfigureCitationRegex.Match(text, start, regionEnd - start); match.Success; match = match.NextMatch())
                {
                    checkCancellation();
                    bool chinese = match.Groups["cn"].Success;
                    if (IsCaption(text, match, chinese)) continue;

                    int figNum = ParseSeriesNumber(match.Groups["id"].Value, out bool explicitS);
                    bool supplement = match.Groups["supp"].Success || explicitS;
                    bool isExtended = match.Groups["ext"].Success;
                    int seriesIndex = ResolveSeriesIndex(false, supplement, isExtended);

                    var panels = ExpandPanelTokens(match.Groups["panels"].Value);
                    if (panels.Count == 0) continue;

                    var state = GetState(seriesIndex, figNum);
                    var marker = new Marker { Start = match.Index, Length = match.Length, Number = figNum };
                    foreach (char p in panels)
                    {
                        if (state.CitedPanels.Add(p))
                            state.FirstCiteMarker[p] = marker;
                    }
                }

                // 2. Collect caption subfigure definitions
                for (var match = Labels.Match(text, start, regionEnd - start); match.Success; match = match.NextMatch())
                {
                    checkCancellation();
                    if (match.Groups["table"].Success) continue;
                    var ids = match.Groups["id"].Captures;
                    if (ids.Count != 1 || match.Groups["panel"].Success || match.Groups["plural"].Success) continue;
                    bool chinese = match.Groups["cn"].Success;
                    if (!IsCaption(text, match, chinese)) continue;

                    int lineStart = match.Index + match.Length;
                    int lineEnd = text.IndexOfAny(LineEnds, lineStart);
                    if (lineEnd < 0) lineEnd = text.Length;
                    if (lineEnd > regionEnd) lineEnd = regionEnd;
                    if (lineEnd <= lineStart) continue;

                    int figNum = ParseSeriesNumber(ids[0].Value, out bool explicitS);
                    bool supplement = match.Groups["supp"].Success || explicitS;
                    bool isExtended = match.Groups["ext"].Success;
                    int seriesIndex = ResolveSeriesIndex(false, supplement, isExtended);

                    var detected = new List<char>();
                    var seen = new HashSet<char>();
                    for (var pm = CaptionPanelRegex.Match(text, lineStart, lineEnd - lineStart); pm.Success; pm = pm.NextMatch())
                    {
                        char p = char.ToLowerInvariant(pm.Groups["p"].Value[0]);
                        if (p < 'a' || p > 'z') continue;
                        if (p > 'p' && (detected.Count == 0 || p > detected.Max() + 1)) continue;
                        if (seen.Add(p)) detected.Add(p);
                    }
                    if (detected.Count < 2) continue;

                    var state = GetState(seriesIndex, figNum);
                    if (state.CaptionMarker == null)
                    {
                        state.CaptionMarker = new Marker { Start = match.Index, Length = match.Length, Number = figNum };
                        foreach (char p in detected)
                        {
                            if (state.CaptionPanels.Add(p))
                                state.OrderedCaptionPanels.Add(p);
                        }
                    }
                }
            }

            return states;
        }

        internal static Dictionary<(int Series, int Number), SubfigureOverview> ReadSubfigureOverviews(
            string text, System.Threading.CancellationToken token)
        {
            var result = new Dictionary<(int Series, int Number), SubfigureOverview>();
            if (string.IsNullOrEmpty(text)) return result;
            token.ThrowIfCancellationRequested();

            int end = ProtectedRangeService.FindReferencesSectionInText(text, 0, token)?.Start ?? text.Length;
            var regions = new List<(int Start, int End)>();
            if (end > 0) regions.Add((0, end));
            for (int line = end; line < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int stop = text.IndexOfAny(LineEnds, line);
                if (stop < 0) break;
                if (stop - line <= 100 && SubmissionLength.IsCaptionHeading(
                    SubmissionSections.HeadingKey(text.Substring(line, stop - line))))
                {
                    if (stop + 1 < text.Length) regions.Add((stop + 1, text.Length));
                    break;
                }
                line = stop + 1;
            }

            var states = CollectFigurePanelStates(text, regions, token.ThrowIfCancellationRequested);

            foreach (var kv in states)
            {
                token.ThrowIfCancellationRequested();
                var (seriesIndex, figNum) = kv.Key;
                var state = kv.Value;
                bool hasCaption = state.CaptionPanels.Count >= 2 && state.CaptionMarker != null;
                var overview = new SubfigureOverview
                {
                    SeriesIndex = seriesIndex,
                    Number = figNum,
                    HasCaptionPanels = hasCaption,
                    CaptionMarker = state.CaptionMarker
                };
                overview.CaptionPanels.AddRange(state.OrderedCaptionPanels);
                overview.CitedPanels.AddRange(state.CitedPanels.OrderBy(c => c));
                foreach (var pm in state.FirstCiteMarker)
                    overview.PanelCiteMarkers[pm.Key] = pm.Value;

                if (hasCaption)
                {
                    char minCap = state.CaptionPanels.Min();
                    char maxCap = state.CaptionPanels.Max();
                    char startChar = minCap == 'b' ? 'a' : minCap;
                    for (char c = startChar; c <= maxCap; c++)
                    {
                        if (!state.CaptionPanels.Contains(c))
                            overview.MissingCaptionPanels.Add(c);
                    }
                }

                var reportedBodyGap = new HashSet<char>();
                if (state.CitedPanels.Count >= 2)
                {
                    char minCite = state.CitedPanels.Min();
                    char maxCite = state.CitedPanels.Max();
                    char startChar = minCite == 'b' ? 'a' : minCite;
                    char firstAfterGap = '\0';
                    for (char c = startChar; c <= maxCite; c++)
                    {
                        if (state.CitedPanels.Contains(c))
                        {
                            if (overview.MissingBodyPanels.Count > 0 && firstAfterGap == '\0')
                                firstAfterGap = c;
                            continue;
                        }
                        if (!hasCaption)
                        {
                            overview.MissingBodyPanels.Add(c);
                            reportedBodyGap.Add(c);
                        }
                    }
                    if (overview.MissingBodyPanels.Count > 0)
                    {
                        overview.FirstCiteMarker = (firstAfterGap != '\0' && state.FirstCiteMarker.TryGetValue(firstAfterGap, out var m))
                            ? m : state.FirstCiteMarker.Values.First();
                    }
                }
                if (overview.FirstCiteMarker == null && state.FirstCiteMarker.Count > 0)
                    overview.FirstCiteMarker = state.FirstCiteMarker.OrderBy(p => p.Key).First().Value;

                if (hasCaption && state.CitedPanels.Count > 0)
                {
                    foreach (char p in state.OrderedCaptionPanels)
                    {
                        if (!state.CitedPanels.Contains(p) && !reportedBodyGap.Contains(p))
                            overview.UncitedCaptionPanels.Add(p);
                    }
                }
                if (hasCaption)
                {
                    foreach (char p in state.CitedPanels.OrderBy(c => c))
                    {
                        if (!state.CaptionPanels.Contains(p))
                            overview.UndefinedCitedPanels.Add(p);
                    }
                }

                var union = new SortedSet<char>();
                foreach (char c in state.CaptionPanels) union.Add(c);
                foreach (char c in state.CitedPanels) union.Add(c);
                if (union.Count > 0)
                {
                    char minAll = union.Min == 'b' ? 'a' : union.Min;
                    char maxAll = union.Max;
                    string figLabel = FormatFigureLabel(seriesIndex, figNum);
                    for (char c = minAll; c <= maxAll; c++)
                    {
                        bool inCap = state.CaptionPanels.Contains(c);
                        bool inCite = state.CitedPanels.Contains(c);
                        PanelStatus status;
                        string reason;
                        if (hasCaption && inCap && inCite)
                        {
                            status = PanelStatus.Complete;
                            reason = $"{figLabel}({c})：图注与正文引用已匹配。";
                        }
                        else if (hasCaption && inCap && !inCite)
                        {
                            status = state.CitedPanels.Count > 0 ? PanelStatus.Uncited : PanelStatus.Complete;
                            reason = state.CitedPanels.Count > 0
                                ? $"{figLabel}({c})：图注已定义，但正文分图引用未提及。"
                                : $"{figLabel}({c})：图注已定义（正文整体引用）。";
                        }
                        else if (hasCaption && !inCap && inCite)
                        {
                            status = PanelStatus.MissingInCaption;
                            reason = $"{figLabel}({c})：正文已引用，但图注中未识别到该子图。";
                        }
                        else if (hasCaption && !inCap && !inCite)
                        {
                            status = PanelStatus.MissingInSequence;
                            reason = $"{figLabel}({c})：图注子图编号疑似遗漏。";
                        }
                        else if (!hasCaption && inCite)
                        {
                            status = PanelStatus.Complete;
                            reason = $"{figLabel}({c})：正文已引用（未识别到多子图图注）。";
                        }
                        else
                        {
                            status = PanelStatus.MissingInSequence;
                            reason = $"{figLabel}({c})：正文子图引用序列疑似遗漏。";
                        }
                        overview.Entries.Add(new SubfigurePanelEntry
                        {
                            Label = c,
                            Status = status,
                            Reason = reason
                        });
                    }
                }

                result[kv.Key] = overview;
            }

            return result;
        }

        private static string FormatPanelList(IEnumerable<char> panels) =>
            string.Join(", ", panels.Select(c => "(" + c + ")"));
    }
}

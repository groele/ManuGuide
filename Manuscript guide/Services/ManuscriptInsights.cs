using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    internal sealed partial class ManuscriptInsights
    {
        internal const int TextLimit = 2000000;

        private const int RowLimit = 500;

        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };

        internal readonly List<SubmissionCheck> Sections = new List<SubmissionCheck>();

        internal readonly Dictionary<SubmissionCheck, (int Words, int Han)> ChapterCounts =
            new Dictionary<SubmissionCheck, (int, int)>();

        internal readonly List<SubmissionCheck> Links = new List<SubmissionCheck>();

        internal readonly Dictionary<SubmissionCheck, string> LinkedCaption = new Dictionary<SubmissionCheck, string>();

        internal readonly List<SubmissionCheck> Inventory = new List<SubmissionCheck>();

        internal readonly List<SubmissionCheck> Problems = new List<SubmissionCheck>();

        internal readonly List<SubmissionCheck> Citations = new List<SubmissionCheck>();

        internal int Words, Han, Characters, Figures, Tables, CitedFigures, CitedTables;

        internal bool Truncated;

        private void Add(List<SubmissionCheck> rows, SubmissionCheck row)
        {
            if (rows.Count < RowLimit) rows.Add(row);
            else Truncated = true;
        }

        internal static ManuscriptInsights Read(string text, bool checkReferences, bool authorYear, CancellationToken token,
            IReadOnlyList<string> tables = null)
        {
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(text)) throw new InvalidOperationException("没有可读取的正文，请检查文档或选区。");
            if (text.Length > TextLimit) throw new InvalidOperationException("可见文本超过 200 万字符，请缩小范围后重试。");
            var result = new ManuscriptInsights();
            var captions = checkReferences ? null : new HashSet<int>();
            result.ReadFigures(text, checkReferences, token, captions);
            if (!checkReferences) result.Measure(text, token, captions, tables);
            if (checkReferences)
            {
                foreach (var row in SubmissionReadiness.Inspect(text, token))
                    if ((row.RuleId == "readiness.reference" || row.RuleId == "readiness.scope") && row.Level != SubmissionLevel.Info)
                    {
                        result.Add(result.Problems, row);
                        result.Add(result.Links, row);
                    }
                result.Citations.AddRange(authorYear ? SubmissionAuthorYear.Inspect(text, token) :
                    SubmissionReferences.InspectCancellable(text, token));
                if (!authorYear)
                {
                    foreach (var dup in ManuscriptConsistencyScanner.FindDuplicateBibliographyEntries(text, token))
                    {
                        if (dup.SameDoi) continue; // DOI duplicates are already reported by SubmissionReferences.
                        result.Add(result.Citations, new SubmissionCheck(SubmissionLevel.Review,
                            $"参考文献 [{dup.FirstNum}] 与 [{dup.DupNum}] · 疑似重复收录同一文献",
                            dup.DupSnippet, dup.DupSnippet));
                    }
                }
            }
            token.ThrowIfCancellationRequested();
            return result;
        }

        private void Measure(string text, CancellationToken token, ISet<int> captions, IReadOnlyList<string> tables)
        {
            SubmissionLength.Count(text, 0, text.Length, token, out Words, out Han);
            for (int i = 0; i < text.Length; i++)
            {
                if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                if (char.IsWhiteSpace(text[i]) || char.IsControl(text[i]) || text[i] == '\ufffc') continue;
                if (char.IsSurrogatePair(text, i)) i++;
                Characters++;
            }

            CountSections(text, token, captions, tables);
        }

        // Keep the matched label in a short context. Repeated "Fig. 1" labels by
        // themselves are rarely unique enough to navigate to safely in Word.
        private static string Context(string text, ManuscriptConsistencyScanner.Marker marker)
        {
            int from = marker.Start, end = marker.Start + marker.Length;
            while (from > 0 && marker.Start - from < 40 && Array.IndexOf(Breaks, text[from - 1]) < 0) from--;
            if (from > 0 && char.IsLetterOrDigit(text[from - 1]))
                while (from < marker.Start && char.IsLetterOrDigit(text[from])) from++;
            while (end < text.Length && end - from < 96 && Array.IndexOf(Breaks, text[end]) < 0) end++;
            end = Math.Min(end, from + 96);
            if (end < text.Length && char.IsLowSurrogate(text[end])) end--;
            return text.Substring(from, end - from).Trim();
        }

        private void ReadFigures(string text, bool inspect, CancellationToken token, ISet<int> captions)
        {
            var groups = ManuscriptConsistencyScanner.ReadCaptionSeries(text, token, captions);
            var labels = new[] { "图 ", "表 ", "图 S", "表 S", "Extended Data 图 ", "Extended Data 表 " };
            var seriesNames = new[] { "主图", "主表", "支撑图", "支撑表", "Extended Data 图", "Extended Data 表" };
            var shortTags = new[] { "图", "表", "图 S", "表 S", "ED 图", "ED 表" };
            var subfigures = inspect ? ManuscriptConsistencyScanner.ReadSubfigureOverviews(text, token) : null;

            for (int i = 0; i < groups.Length; i++)
            {
                var group = groups[i];
                if (i % 2 == 0) { Figures += group.Captions.Count; CitedFigures += group.References.Count; }
                else { Tables += group.Captions.Count; CitedTables += group.References.Count; }
                if (!inspect) continue;

                string label = labels[i];
                void Flag(ManuscriptConsistencyScanner.Marker marker, string reason)
                {
                    string context = Context(text, marker);
                    Add(Problems, new SubmissionCheck(SubmissionLevel.Review, label + marker.Number + " · " + reason,
                        context, context));
                }

                foreach (var marker in group.Duplicates) Flag(marker, "题注编号重复");
                if (group.AmbiguousRange)
                    Add(Problems, new SubmissionCheck(SubmissionLevel.Unknown, label.TrimEnd() + " · 引用范围不明确",
                        "请手动核对倒序或跨度过大的编号范围，未据此推断题注缺引。"));

                var firstOrderReversed = new HashSet<int>();
                if (!group.AmbiguousRange && group.OrderedReferences.Count > 1)
                {
                    int maxSeen = 0;
                    foreach (var refMarker in group.OrderedReferences)
                    {
                        token.ThrowIfCancellationRequested();
                        if (refMarker.Number < maxSeen && !group.VisibleReferences.Contains(refMarker.Number))
                        {
                            firstOrderReversed.Add(refMarker.Number);
                            Flag(refMarker, $"首次引用倒序，前文已先提及 {maxSeen}");
                        }
                        if (refMarker.Number > maxSeen) maxSeen = refMarker.Number;
                    }
                }

                if (group.Captions.Count == 0 && !group.AmbiguousRange && group.References.Count >= 2 &&
                    (group.References.ContainsKey(1) || group.VisibleReferences.Contains(1)))
                {
                    var citedNumbers = group.References.Keys.ToList();
                    if (!group.References.ContainsKey(1) && group.VisibleReferences.Contains(1))
                        citedNumbers.Add(1);
                    citedNumbers.Sort();
                    for (int k = 1; k < citedNumbers.Count; k++)
                    {
                        int prev = citedNumbers[k - 1];
                        int curr = citedNumbers[k];
                        if (curr <= prev + 1) continue;
                        var missingNums = new List<string>();
                        for (int m = prev + 1; m < curr && missingNums.Count < 10; m++)
                        {
                            if (!group.VisibleReferences.Contains(m))
                                missingNums.Add(FormatShortNumber(i, m));
                        }
                        if (missingNums.Count > 0)
                            Flag(group.References[curr], $"正文引用跳跃，疑似遗漏 {string.Join("、", missingNums)}");
                    }
                }

                int last = 0;
                foreach (var marker in group.OrderedCaptions)
                {
                    token.ThrowIfCancellationRequested();
                    int n = marker.Number;
                    string context = Context(text, marker);
                    bool cited = group.References.ContainsKey(n) || group.VisibleReferences.Contains(n);
                    Add(Inventory, new SubmissionCheck(SubmissionLevel.Info, label + n +
                        (cited ? " · 有正文提及" : " · 未识别到提及"), context, context));
                    if (n < last) Flag(marker, $"编号倒序，前一项为 {last}");
                    else if (last > 0 && n > last + 1 && !group.Captions.ContainsKey(n - 1))
                        Flag(marker, $"编号跳跃，前一项为 {last}");
                    last = n;
                    if (!cited && !group.AmbiguousRange) Flag(marker, "未识别到正文引用");
                }

                var duplicates = new HashSet<int>(group.Duplicates.Select(d => d.Number));
                foreach (var pair in group.References.OrderBy(p => p.Value.Start))
                {
                    token.ThrowIfCancellationRequested();
                    bool matched = group.Captions.TryGetValue(pair.Key, out var caption);
                    if (!matched) Flag(pair.Value, "未找到对应题注");
                    string target = Context(text, pair.Value);
                    bool ambiguous = matched && duplicates.Contains(pair.Key);
                    var link = new SubmissionCheck(matched && !ambiguous ? SubmissionLevel.Info : SubmissionLevel.Review,
                        label + pair.Key + (ambiguous ? " · 多个题注" : matched ? " · 已匹配题注" : " · 缺少题注"),
                        target, target);
                    if (matched && !ambiguous && Links.Count < RowLimit)
                        LinkedCaption.Add(link, Context(text, caption));
                    Add(Links, link);
                }

                // Collect subfigure problems for this figure series
                var seriesSubfigures = new Dictionary<int, ManuscriptConsistencyScanner.SubfigureOverview>();
                if (i % 2 == 0 && subfigures != null)
                {
                    foreach (var kv in subfigures)
                    {
                        if (kv.Key.Series != i) continue;
                        var sf = kv.Value;
                        seriesSubfigures[sf.Number] = sf;
                        if (!sf.HasIssue) continue;
                        if (sf.MissingCaptionPanels.Count > 0 && sf.CaptionMarker != null)
                        {
                            string ctx = Context(text, sf.CaptionMarker);
                            Add(Problems, new SubmissionCheck(SubmissionLevel.Review,
                                $"{label}{sf.Number} · 图注子图疑似遗漏 {FormatPanelList(sf.MissingCaptionPanels)}", ctx, ctx));
                        }
                        if (sf.MissingBodyPanels.Count > 0 && sf.FirstCiteMarker != null)
                        {
                            string ctx = Context(text, sf.FirstCiteMarker);
                            Add(Problems, new SubmissionCheck(SubmissionLevel.Review,
                                $"{label}{sf.Number} · 正文子图引用疑似遗漏 {FormatPanelList(sf.MissingBodyPanels)}", ctx, ctx));
                        }
                        if (sf.UncitedCaptionPanels.Count > 0 && sf.CaptionMarker != null)
                        {
                            string ctx = Context(text, sf.CaptionMarker);
                            Add(Problems, new SubmissionCheck(SubmissionLevel.Review,
                                $"{label}{sf.Number} · 子图 {FormatPanelList(sf.UncitedCaptionPanels)} 未在正文分图引用中出现", ctx, ctx));
                        }
                        if (sf.UndefinedCitedPanels.Count > 0 && sf.PanelCiteMarkers.TryGetValue(sf.UndefinedCitedPanels[0], out var undefMarker))
                        {
                            string ctx = Context(text, undefMarker);
                            Add(Problems, new SubmissionCheck(SubmissionLevel.Review,
                                $"{label}{sf.Number} · 正文引用了图注未定义的子图 {FormatPanelList(sf.UndefinedCitedPanels)}", ctx, ctx));
                        }
                    }
                }

                BuildFigureSeriesBoard(
                    text, i, seriesNames[i], shortTags[i], label,
                    group, duplicates, firstOrderReversed, seriesSubfigures);
            }

            if (inspect) ReadEquationBoards(text, token);
        }
    }
}

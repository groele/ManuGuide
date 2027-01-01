using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    // Pure analysis of a single visible main-story snapshot. No Word objects on worker threads.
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

        internal enum FigureSlotStatus { Complete, Warning, Missing }

        internal sealed class FigureSlot
        {
            public int SeriesIndex { get; set; }
            public int Number { get; set; }
            public string DisplayLabel { get; set; }
            public string FullLabel { get; set; }
            public FigureSlotStatus Status { get; set; }
            public string BadgeText { get; set; }
            public string SummaryLine { get; set; }
            public bool HasCaption { get; set; }
            public bool HasCitation { get; set; }
            public bool IsDuplicate { get; set; }
            public bool IsGap { get; set; }
            public bool IsFirstOrderReversed { get; set; }
            public string CaptionTarget { get; set; }
            public string CitationTarget { get; set; }
            public ManuscriptConsistencyScanner.SubfigureOverview Subfigures { get; set; }
            public Dictionary<char, string> SubfigureTargets { get; } = new Dictionary<char, string>();
        }

        internal sealed class FigureSeriesBoard
        {
            public int SeriesIndex { get; set; }
            public string SeriesName { get; set; }
            public string ShortTag { get; set; }
            public int CaptionCount { get; set; }
            public int CitedCount { get; set; }
            public int GapCount { get; set; }
            public int WarningCount { get; set; }
            public int SubfigureIssueCount { get; set; }
            public List<FigureSlot> Slots { get; } = new List<FigureSlot>();
        }

        internal readonly List<FigureSeriesBoard> FigureBoards = new List<FigureSeriesBoard>();
        internal int BoardCompleteCount, BoardWarningCount, BoardMissingCount, SubfigureIssueCount;

        private static string FormatPanelList(IEnumerable<char> panels) =>
            string.Join(", ", panels.Select(c => "(" + c + ")"));

        private static string FormatShortNumber(int seriesIndex, int number)
        {
            if (seriesIndex == 2 || seriesIndex == 3) return "S" + number;
            if (seriesIndex == 4 || seriesIndex == 5) return "ED " + number;
            return number.ToString();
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

                // Build interactive numbering board for this series
                var present = new SortedSet<int>();
                foreach (int k in group.Captions.Keys) present.Add(k);
                foreach (int k in group.References.Keys) present.Add(k);
                foreach (int k in seriesSubfigures.Keys) present.Add(k);
                if (present.Count == 0) continue;

                var board = new FigureSeriesBoard
                {
                    SeriesIndex = i,
                    SeriesName = seriesNames[i],
                    ShortTag = shortTags[i],
                    CaptionCount = group.Captions.Count,
                    CitedCount = group.References.Count
                };

                var slotsToBuild = new SortedSet<int>(present);
                int prevNum = present.Min == 2 ? 0 : -1;
                if (prevNum == 0 && !group.VisibleCaptions.Contains(1) && !group.VisibleReferences.Contains(1))
                    slotsToBuild.Add(1);
                prevNum = -1;
                foreach (int n in present)
                {
                    if (prevNum > 0 && n > prevNum + 1 && n - prevNum <= 10)
                    {
                        for (int g = prevNum + 1; g < n; g++)
                        {
                            if (!group.VisibleCaptions.Contains(g) && !group.VisibleReferences.Contains(g))
                                slotsToBuild.Add(g);
                        }
                    }
                    prevNum = n;
                }

                foreach (int n in slotsToBuild)
                {
                    string display = FormatShortNumber(i, n);
                    string full = label + n;
                    bool isPresent = present.Contains(n);
                    if (!isPresent)
                    {
                        board.Slots.Add(new FigureSlot
                        {
                            SeriesIndex = i,
                            Number = n,
                            DisplayLabel = display,
                            FullLabel = full,
                            Status = FigureSlotStatus.Missing,
                            BadgeText = "缺",
                            IsGap = true,
                            SummaryLine = $"疑似漏号：未识别到 {full} 的题注与正文引用。"
                        });
                        board.GapCount++;
                        BoardMissingCount++;
                        continue;
                    }

                    bool hasCap = group.Captions.TryGetValue(n, out var capMarker);
                    bool hasCite = group.References.TryGetValue(n, out var citeMarker);
                    bool isDup = duplicates.Contains(n);
                    bool isRev = firstOrderReversed.Contains(n);
                    seriesSubfigures.TryGetValue(n, out var sf);

                    var slot = new FigureSlot
                    {
                        SeriesIndex = i,
                        Number = n,
                        DisplayLabel = display,
                        FullLabel = full,
                        HasCaption = hasCap,
                        HasCitation = hasCite,
                        IsDuplicate = isDup,
                        IsFirstOrderReversed = isRev,
                        CaptionTarget = hasCap ? Context(text, capMarker) : null,
                        CitationTarget = hasCite ? Context(text, citeMarker) : null,
                        Subfigures = sf
                    };
                    if (sf != null)
                    {
                        foreach (var pm in sf.PanelCiteMarkers)
                            slot.SubfigureTargets[pm.Key] = Context(text, pm.Value);
                    }

                    if (isDup)
                    {
                        slot.Status = FigureSlotStatus.Missing;
                        slot.BadgeText = "重";
                        slot.SummaryLine = $"{full} 题注编号重复，请核对编号及正文引用。";
                        board.GapCount++;
                        BoardMissingCount++;
                    }
                    else if (!hasCap && hasCite && group.Captions.Count > 0)
                    {
                        slot.Status = FigureSlotStatus.Warning;
                        slot.BadgeText = "无注";
                        slot.SummaryLine = "正文已引用，但未找到对应题注。";
                        board.WarningCount++;
                        BoardWarningCount++;
                    }
                    else if (hasCap && !hasCite && !group.AmbiguousRange)
                    {
                        slot.Status = FigureSlotStatus.Warning;
                        slot.BadgeText = "未引";
                        slot.SummaryLine = "有题注，但未识别到正文引用。";
                        board.WarningCount++;
                        BoardWarningCount++;
                    }
                    else if (sf != null && sf.HasIssue)
                    {
                        var reasons = new List<string>();
                        if (sf.MissingCaptionPanels.Count > 0) reasons.Add("图注漏标 " + FormatPanelList(sf.MissingCaptionPanels));
                        if (sf.MissingBodyPanels.Count > 0) reasons.Add("正文漏引 " + FormatPanelList(sf.MissingBodyPanels));
                        if (sf.UncitedCaptionPanels.Count > 0) reasons.Add("未引子图 " + FormatPanelList(sf.UncitedCaptionPanels));
                        if (sf.UndefinedCitedPanels.Count > 0) reasons.Add("图注无 " + FormatPanelList(sf.UndefinedCitedPanels));
                        slot.Status = FigureSlotStatus.Warning;
                        slot.BadgeText = "子图!";
                        slot.SummaryLine = "子图异常：" + string.Join("；", reasons) + "。";
                        board.WarningCount++;
                        board.SubfigureIssueCount++;
                        BoardWarningCount++;
                        SubfigureIssueCount++;
                    }
                    else if (isRev)
                    {
                        slot.Status = FigureSlotStatus.Warning;
                        slot.BadgeText = "倒序";
                        slot.SummaryLine = "正文首次引用顺序倒序。";
                        board.WarningCount++;
                        BoardWarningCount++;
                    }
                    else
                    {
                        slot.Status = FigureSlotStatus.Complete;
                        slot.BadgeText = "";
                        if (sf != null && sf.Entries.Count > 0)
                            slot.SummaryLine = $"编号正常 · 子图 ({sf.Entries.First().Label})–({sf.Entries.Last().Label}) 完整。";
                        else if (hasCap && hasCite)
                            slot.SummaryLine = "题注与正文引用已匹配。";
                        else if (hasCite)
                            slot.SummaryLine = "正文已连续引用（独立文件/外部题注）。";
                        else
                            slot.SummaryLine = "已识别到题注。";
                        BoardCompleteCount++;
                    }

                    board.Slots.Add(slot);
                }

                FigureBoards.Add(board);
            }

            if (inspect)
            {
                var eqGroups = ManuscriptConsistencyScanner.ReadEquationSeries(text, token);
                var eqNames = new[] { "公式", "补充公式" };
                var eqTags = new[] { "式", "式 S" };
                for (int e = 0; e < eqGroups.Length; e++)
                {
                    var eqGroup = eqGroups[e];
                    var present = new SortedSet<int>();
                    foreach (int k in eqGroup.Captions.Keys) present.Add(k);
                    foreach (int k in eqGroup.References.Keys) present.Add(k);
                    if (present.Count == 0) continue;

                    string prefix = e == 1 ? "S" : "";
                    var eqBoard = new FigureSeriesBoard
                    {
                        SeriesIndex = 6 + e,
                        SeriesName = eqNames[e],
                        ShortTag = eqTags[e],
                        CaptionCount = eqGroup.Captions.Count,
                        CitedCount = eqGroup.References.Count
                    };
                    var eqDupSet = new HashSet<int>(eqGroup.Duplicates.Select(d => d.Number));
                    var slotsToBuild = new SortedSet<int>(present);
                    if (present.Min == 2 && !eqGroup.VisibleCaptions.Contains(1) && !eqGroup.VisibleReferences.Contains(1))
                        slotsToBuild.Add(1);
                    int prev = -1;
                    foreach (int n in present)
                    {
                        if (prev > 0 && n > prev + 1 && n - prev <= 10)
                        {
                            for (int g = prev + 1; g < n; g++)
                                if (!eqGroup.VisibleCaptions.Contains(g) && !eqGroup.VisibleReferences.Contains(g))
                                    slotsToBuild.Add(g);
                        }
                        prev = n;
                    }

                    foreach (int n in slotsToBuild)
                    {
                        string display = $"({prefix}{n})";
                        string full = $"{eqNames[e]} ({prefix}{n})";
                        if (!present.Contains(n))
                        {
                            eqBoard.Slots.Add(new FigureSlot
                            {
                                SeriesIndex = 6 + e,
                                Number = n,
                                DisplayLabel = display,
                                FullLabel = full,
                                Status = FigureSlotStatus.Missing,
                                BadgeText = "缺",
                                IsGap = true,
                                SummaryLine = $"疑似漏号：未识别到 {full}。"
                            });
                            eqBoard.GapCount++;
                            BoardMissingCount++;
                            continue;
                        }

                        bool hasEq = eqGroup.Captions.TryGetValue(n, out var eqMarker);
                        bool hasCite = eqGroup.References.TryGetValue(n, out var eqCiteMarker);
                        bool isDup = eqDupSet.Contains(n);
                        var slot = new FigureSlot
                        {
                            SeriesIndex = 6 + e,
                            Number = n,
                            DisplayLabel = display,
                            FullLabel = full,
                            HasCaption = hasEq,
                            HasCitation = hasCite,
                            IsDuplicate = isDup,
                            CaptionTarget = hasEq ? Context(text, eqMarker) : null,
                            CitationTarget = hasCite ? Context(text, eqCiteMarker) : null
                        };
                        if (isDup)
                        {
                            slot.Status = FigureSlotStatus.Missing;
                            slot.BadgeText = "重";
                            slot.SummaryLine = $"{full} 编号重复。";
                            eqBoard.GapCount++;
                            BoardMissingCount++;
                        }
                        else if (!hasEq && hasCite && eqGroup.Captions.Count > 0)
                        {
                            slot.Status = FigureSlotStatus.Warning;
                            slot.BadgeText = "无式";
                            slot.SummaryLine = $"正文引用了 {full}，但未找到对应公式行末编号。";
                            eqBoard.WarningCount++;
                            BoardWarningCount++;
                        }
                        else
                        {
                            slot.Status = FigureSlotStatus.Complete;
                            slot.BadgeText = "";
                            slot.SummaryLine = hasEq && hasCite ? "公式与正文引用已匹配。" : hasEq ? "已识别到公式编号。" : "正文已引用该公式。";
                            BoardCompleteCount++;
                        }
                        eqBoard.Slots.Add(slot);
                    }
                    FigureBoards.Add(eqBoard);
                }
            }
        }
    }
}

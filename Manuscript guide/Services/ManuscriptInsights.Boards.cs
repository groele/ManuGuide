using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    internal sealed partial class ManuscriptInsights
    {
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

        private static SortedSet<int> ExpandSlotGaps(SortedSet<int> present, ManuscriptConsistencyScanner.Series group)
        {
            var slotsToBuild = new SortedSet<int>(present);
            if (present.Min == 2 && !group.VisibleCaptions.Contains(1) && !group.VisibleReferences.Contains(1))
                slotsToBuild.Add(1);
            int prev = -1;
            foreach (int n in present)
            {
                if (prev > 0 && n > prev + 1 && n - prev <= 10)
                {
                    for (int g = prev + 1; g < n; g++)
                    {
                        if (!group.VisibleCaptions.Contains(g) && !group.VisibleReferences.Contains(g))
                            slotsToBuild.Add(g);
                    }
                }
                prev = n;
            }
            return slotsToBuild;
        }

        private void BuildFigureSeriesBoard(
            string text,
            int seriesIndex,
            string seriesName,
            string shortTag,
            string label,
            ManuscriptConsistencyScanner.Series group,
            HashSet<int> duplicates,
            HashSet<int> firstOrderReversed,
            Dictionary<int, ManuscriptConsistencyScanner.SubfigureOverview> seriesSubfigures)
        {
            var present = new SortedSet<int>();
            foreach (int k in group.Captions.Keys) present.Add(k);
            foreach (int k in group.References.Keys) present.Add(k);
            foreach (int k in seriesSubfigures.Keys) present.Add(k);
            if (present.Count == 0) return;

            var board = new FigureSeriesBoard
            {
                SeriesIndex = seriesIndex,
                SeriesName = seriesName,
                ShortTag = shortTag,
                CaptionCount = group.Captions.Count,
                CitedCount = group.References.Count
            };

            foreach (int n in ExpandSlotGaps(present, group))
            {
                string display = FormatShortNumber(seriesIndex, n);
                string full = label + n;
                if (!present.Contains(n))
                {
                    board.Slots.Add(new FigureSlot
                    {
                        SeriesIndex = seriesIndex,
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
                    SeriesIndex = seriesIndex,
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

                ClassifyFigureSlot(board, slot, full, group, hasCap, hasCite, isDup, isRev, sf);
                board.Slots.Add(slot);
            }

            FigureBoards.Add(board);
        }

        private void ClassifyFigureSlot(
            FigureSeriesBoard board,
            FigureSlot slot,
            string full,
            ManuscriptConsistencyScanner.Series group,
            bool hasCap,
            bool hasCite,
            bool isDup,
            bool isRev,
            ManuscriptConsistencyScanner.SubfigureOverview sf)
        {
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
        }

        private void ReadEquationBoards(string text, CancellationToken token)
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

                foreach (int n in ExpandSlotGaps(present, eqGroup))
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

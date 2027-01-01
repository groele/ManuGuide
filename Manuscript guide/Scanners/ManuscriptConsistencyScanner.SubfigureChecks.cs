using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Manuscript_guide.Services;

namespace Manuscript_guide.Scanners
{
    public sealed partial class ManuscriptConsistencyScanner
    {
        private static void CheckSubfigureConsistency(string text, Action<string, Marker, string> report)
        {
            var regions = DocumentScanContext.GetScannableSpans(text)
                .Select(span => (Math.Max(0, span.Start), Math.Min(text.Length, span.End)));
            var states = CollectFigurePanelStates(text, regions, DocumentScanContext.CheckCancellation);

            // 3. Report omissions and mismatches
            foreach (var kv in states)
            {
                DocumentScanContext.CheckCancellation();
                var (seriesIndex, figNum) = kv.Key;
                var state = kv.Value;
                string figLabel = FormatFigureLabel(seriesIndex, figNum);
                bool hasCaption = state.CaptionPanels.Count >= 2 && state.CaptionMarker != null;

                // 3a. Internal gap in caption panels
                if (hasCaption)
                {
                    char minCap = state.CaptionPanels.Min();
                    char maxCap = state.CaptionPanels.Max();
                    char startChar = minCap == 'b' ? 'a' : minCap;
                    var missingInCaption = new List<char>();
                    for (char c = startChar; c <= maxCap; c++)
                    {
                        if (!state.CaptionPanels.Contains(c)) missingInCaption.Add(c);
                    }
                    if (missingInCaption.Count > 0)
                    {
                        report("subfigure_sequence", state.CaptionMarker,
                            $"图注 {figLabel} 的子图编号疑似遗漏 {FormatPanelList(missingInCaption)}，请核对子图标号连续性。");
                    }
                }

                // 3b. Gap in body subfigure citations
                var reportedBodyGap = new HashSet<char>();
                if (state.CitedPanels.Count >= 2)
                {
                    char minCite = state.CitedPanels.Min();
                    char maxCite = state.CitedPanels.Max();
                    char startChar = minCite == 'b' ? 'a' : minCite;
                    var missingInBody = new List<char>();
                    char firstAfterGap = '\0';
                    for (char c = startChar; c <= maxCite; c++)
                    {
                        if (state.CitedPanels.Contains(c))
                        {
                            if (missingInBody.Count > 0 && firstAfterGap == '\0')
                                firstAfterGap = c;
                            continue;
                        }
                        if (!hasCaption)
                        {
                            missingInBody.Add(c);
                            reportedBodyGap.Add(c);
                        }
                    }
                    if (missingInBody.Count > 0)
                    {
                        Marker anchor = (firstAfterGap != '\0' && state.FirstCiteMarker.TryGetValue(firstAfterGap, out var m))
                            ? m : state.FirstCiteMarker.Values.First();
                        report("subfigure_sequence", anchor,
                            $"正文中 {figLabel} 的子图引用疑似遗漏 {FormatPanelList(missingInBody)}，请核对是否漏引子图。");
                    }
                }

                if (!hasCaption) continue;

                // 3c. Caption-defined panels uncited in body (only when body cites specific panels)
                if (state.CitedPanels.Count > 0)
                {
                    var uncited = state.OrderedCaptionPanels
                        .Where(p => !state.CitedPanels.Contains(p) && !reportedBodyGap.Contains(p))
                        .ToList();
                    if (uncited.Count > 0)
                    {
                        report("subfigure_sequence", state.CaptionMarker,
                            $"图注 {figLabel} 定义了子图 {FormatPanelList(uncited)}，但正文分图引用中未出现，请核对是否漏引。");
                    }
                }

                // 3d. Body cites a panel absent from the caption
                foreach (char p in state.CitedPanels.OrderBy(c => c))
                {
                    if (!state.CaptionPanels.Contains(p) && state.FirstCiteMarker.TryGetValue(p, out var citeMarker))
                    {
                        report("subfigure_sequence", citeMarker,
                            $"正文引用了 {figLabel}({p})，但对应图注中未识别到子图 ({p})，请核对子图编号。");
                    }
                }
            }
        }
    }
}

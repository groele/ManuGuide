using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using Microsoft.Office.Interop.Word;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static class ShadingManager
    {
        private const string BookmarkPrefix = "mg_";
        private const string CommentPrefix = "Manuscript Guide";
        private const int UiSliceBudgetMilliseconds = 32;
        internal const string KeywordYellow = "#FFFF33";
        internal const string KeywordGreen = "#5CFF5C";
        internal const string KeywordCyan = "#00E5E5";
        internal const string KeywordPink = "#FF66FF";

        public static void ApplyActiveShading(Range range, string moduleType)
        {
            ApplyActiveShading(range, moduleType, false);
        }

        public static void ApplyActiveShading(Range range, string moduleType, bool allowProtected)
        {
            if (!allowProtected && ProtectedRangeService.IsRangeProtected(range))
            {
                return;
            }

            PluginSettings settings = SettingsManager.Current;
            if (settings.Colors.ContainsKey(moduleType))
            {
                if ((moduleType == "protected" || moduleType == "keyword") && !CanMarkRange(range)) return;
                range.Shading.BackgroundPatternColor = SettingsManager.HexToWdColor(settings.Colors[moduleType]);
            }
        }

        public static void ApplyFadedShading(Range range, string moduleType)
        {
            ApplyFadedShading(range, moduleType, false);
        }

        public static void ApplyFadedShading(Range range, string moduleType, bool allowProtected)
        {
            if (!allowProtected && ProtectedRangeService.IsRangeProtected(range))
            {
                return;
            }

            PluginSettings settings = SettingsManager.Current;
            if (settings.Colors.ContainsKey(moduleType))
            {
                range.Shading.BackgroundPatternColor = SettingsManager.GetFadedColor(settings.Colors[moduleType]);
            }
        }

        public static void ClearModuleShading(Document doc, string moduleType)
        {
            ClearPluginBookmarks(doc, moduleType);
        }

        public static Task<int> ClearModuleShadingAsync(Document doc, string moduleType, CancellationToken cancellationToken)
        {
            return ClearPluginBookmarksAsync(doc, moduleType, cancellationToken);
        }

        public static async Task ClearPluginTracesAsync(
            Document doc,
            string moduleType,
            CancellationToken cancellationToken,
            bool recoverOrphanShading = false)
        {
            await ClearPluginBookmarksAsync(doc, moduleType, cancellationToken);
            if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase))
            {
                await ClearPluginCommentsAsync(doc, cancellationToken);
                CorrectionTracker.Instance.Clear(doc);
            }

            if (recoverOrphanShading)
            {
                await ClearOrphanPluginShadingAsync(doc, moduleType, cancellationToken);
                if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase) &&
                    !SettingsManager.IsRuleEnabled("global", "preserve_user_highlights"))
                {
                    await ClearManualHighlightsAsync(doc, cancellationToken);
                }
            }
        }

        public static void ClearPluginTraces(Document doc, string moduleType)
        {
            ClearPluginBookmarks(doc, moduleType);

            if (moduleType == "all")
            {
                ClearPluginComments(doc);
                CorrectionTracker.Instance.Clear(doc);
            }
        }

        private static void ClearPluginBookmarks(Document doc, string moduleType)
        {
            if (doc == null || doc.Bookmarks.Count == 0)
            {
                return;
            }

            string modulePrefix = string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase)
                ? BookmarkPrefix
                : CorrectionTracker.GetBookmarkPrefixForModule(moduleType);
            bool allowProtectedClear =
                string.Equals(moduleType, "protected", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase);
            string protectedPrefix = CorrectionTracker.GetBookmarkPrefixForModule("protected");

            var colors = GetBookmarkShadingColors(moduleType);
            var targets = new List<Bookmark>();
            foreach (Bookmark bookmark in doc.Bookmarks)
            {
                try
                {
                    if (ShouldClearBookmark(bookmark.Name, modulePrefix, allowProtectedClear, protectedPrefix))
                    {
                        targets.Add(bookmark);
                    }
                }
                catch
                {
                }
            }

            foreach (Bookmark bookmark in targets)
            {
                try
                {
                    bool isProtectedMarker = bookmark.Name.StartsWith(protectedPrefix, StringComparison.OrdinalIgnoreCase);
                    if (!allowProtectedClear && !isProtectedMarker && ProtectedRangeService.IsRangeProtected(bookmark.Range))
                    {
                        continue;
                    }

                    ClearPluginRangeTrace(bookmark.Range, colors);
                    bookmark.Delete();
                }
                catch
                {
                }
            }
        }

        // Count successful deletions during the same reverse pass. Do not
        // enumerate thousands of unrelated bookmarks again to verify a no-op.
        private static async Task<int> ClearPluginBookmarksAsync(
            Document doc, string moduleType, CancellationToken cancellationToken)
        {
            if (doc == null) return 0;
            var bookmarks = doc.Bookmarks;
            string modulePrefix = string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase)
                ? BookmarkPrefix : CorrectionTracker.GetBookmarkPrefixForModule(moduleType);
            bool allowProtectedClear =
                string.Equals(moduleType, "protected", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase);
            string protectedPrefix = CorrectionTracker.GetBookmarkPrefixForModule("protected");
            var colors = GetBookmarkShadingColors(moduleType);
            int removed = 0, failures = 0;
            var slice = Stopwatch.StartNew();
            for (int i = bookmarks.Count; i >= 1; i--)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    Bookmark bookmark = bookmarks[i];
                    if (ShouldClearBookmark(bookmark.Name, modulePrefix, allowProtectedClear, protectedPrefix))
                    {
                        ClearPluginRangeTrace(bookmark.Range, colors);
                        bookmark.Delete();
                        removed++;
                    }
                }
                catch (System.Runtime.InteropServices.COMException) { failures++; }
                if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    await YieldToWordAsync(cancellationToken);
                    slice.Restart();
                }
            }
            if (failures != 0)
                throw new InvalidOperationException("有 " + failures + " 个书签无法检查或清除，请重试。");
            return removed;
        }

        private static bool ShouldClearBookmark(
            string name,
            string modulePrefix,
            bool allowProtectedClear,
            string protectedPrefix)
        {
            if (string.IsNullOrEmpty(name) ||
                !name.StartsWith(modulePrefix, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (!IsPluginBookmark(name)) return false;
            return allowProtectedClear ||
                   !name.StartsWith(protectedPrefix, StringComparison.OrdinalIgnoreCase);
        }

        internal static bool IsPluginBookmark(string name)
        {
            if (string.IsNullOrEmpty(name) || !name.StartsWith(BookmarkPrefix, StringComparison.OrdinalIgnoreCase)) return false;
            int offset = name.LastIndexOf('_') + 1;
            if (name.Length - offset != 32 || !Guid.TryParseExact(name.Substring(offset), "N", out _)) return false;
            if (offset == BookmarkPrefix.Length) return true;
            if (offset != 7) return false;
            switch (name.Substring(3, 3).ToLowerInvariant())
            {
                case "pun": case "cap": case "das": case "dat": case "ita": case "sub":
                case "wor": case "key": case "pro": return true;
                default: return false;
            }
        }

        internal static bool CanMarkRange(Range range)
        {
            return range != null && range.Shading.BackgroundPatternColor == WdColor.wdColorAutomatic;
        }

        private static bool IsLegacyComment(Comment comment, string text)
        {
            return text.StartsWith(CommentPrefix, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(comment.Author, CommentPrefix, StringComparison.OrdinalIgnoreCase);
        }

        private static async Task ClearPluginCommentsAsync(Document doc, CancellationToken cancellationToken)
        {
            Stopwatch sliceWatch = Stopwatch.StartNew();
            for (int i = doc.Comments.Count; i >= 1; i--)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    Comment comment = doc.Comments[i];
                    string commentText = comment.Range.Text ?? string.Empty;
                    if (IsLegacyComment(comment, commentText))
                    {
                        ClearPluginRangeTrace(comment.Scope);
                        comment.Delete();
                    }
                }
                catch
                {
                }

                if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    await YieldToWordAsync(cancellationToken);
                    sliceWatch.Restart();
                }
            }
        }

        /// <summary>
        /// Recovers plugin shading left behind by older builds or by Word deleting
        /// a bookmark during an in-place text/format rewrite. Word reports
        /// BackgroundPatternColor=Automatic for some paragraphs that contain local
        /// run shading, so the fallback uses bounded WordOpenXML chunks as a cheap,
        /// reliable index and touches COM ranges only for candidate text.
        /// </summary>
        private static async Task ClearOrphanPluginShadingAsync(
            Document doc,
            string moduleType,
            CancellationToken cancellationToken)
        {
            if (doc == null)
            {
                return;
            }

            HashSet<int> pluginColors = GetPluginShadingColors(moduleType);
            if (pluginColors.Count == 0)
            {
                return;
            }

            HashSet<string> pluginFillTokens = new HashSet<string>(
                pluginColors.Select(WdColorToOpenXmlFill),
                StringComparer.OrdinalIgnoreCase);
            Range content = doc.Content;
            int contentStart = content.Start;
            int contentEnd = content.End;
            const int chunkSize = 16384;
            string positioned = null;
            int skipped = 0;

            for (int chunkStart = contentStart; chunkStart < contentEnd; chunkStart += chunkSize)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    int chunkEnd = Math.Min(contentEnd, chunkStart + chunkSize);
                    Range chunkRange = doc.Range(chunkStart, chunkEnd);
                    string chunkXml = chunkRange.WordOpenXML;
                    var plan = await Task.Run(() => ReadShadedRuns(chunkXml, pluginFillTokens,
                        cancellationToken), cancellationToken);
                    if (plan != null && plan.Runs.Count > 0)
                    {
                        string chunkText = chunkRange.Text ?? string.Empty;
                        int length = chunkEnd - chunkStart;
                        List<MultiPatternTextMatch> candidates;
                        if (length == chunkText.Length &&
                            (plan.Text == chunkText || plan.Text == chunkText + "\r"))
                        {
                            // Exact run positions avoid expanding a one-letter marker into
                            // thousands of unrelated occurrences of that letter.
                            candidates = plan.Runs;
                        }
                        else
                        {
                            // Tables and field codes can make Word positions diverge
                            // from the XML text. Use a bounded search in Word coordinates.
                            if (length != chunkText.Length)
                            {
                                if (positioned == null)
                                    positioned = await DocumentSnapshotBuilder.ReadPositionedTextAsync(
                                        doc, content.Text, contentStart, contentEnd,
                                        new List<ProtectedTextRange>(), cancellationToken);
                                chunkText = positioned.Substring(chunkStart - contentStart, length);
                            }
                            candidates = await Task.Run(() => BuildShadedCandidates(chunkText,
                                new HashSet<string>(plan.Runs.Select(x => x.Term), StringComparer.Ordinal),
                                cancellationToken), cancellationToken);
                            if (candidates.Count > MaxFallbackCandidates)
                            {
                                candidates.RemoveRange(MaxFallbackCandidates, candidates.Count - MaxFallbackCandidates);
                                skipped++;
                            }
                        }
                        await ClearShadedCandidatesAsync(doc, chunkRange, candidates,
                            pluginColors, cancellationToken);
                    }
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch
                {
                    skipped++;
                }

                await YieldToWordAsync(cancellationToken);
            }
            if (skipped > 0)
                throw new InvalidOperationException($"有 {skipped} 个正文区块未能完整检查旧底纹。已保留无法确认的标记。");
        }

        private const int MaxFallbackCandidates = 256;

        private static List<MultiPatternTextMatch> BuildShadedCandidates(
            string chunkText,
            HashSet<string> shadedTerms,
            CancellationToken cancellationToken)
        {
            var candidates = new List<MultiPatternTextMatch>();
            if (shadedTerms == null || shadedTerms.Count == 0 || string.IsNullOrEmpty(chunkText))
            {
                return candidates;
            }

            var seen = new HashSet<long>();
            MultiPatternTextMatcher matcher = MultiPatternTextMatcher.Build(shadedTerms, true);
            foreach (MultiPatternTextMatch match in matcher.FindMatches(
                chunkText,
                cancellationToken,
                MaxFallbackCandidates + 1))
            {
                long candidateKey = ((long)match.Start << 32) | (uint)match.Length;
                if (seen.Add(candidateKey))
                {
                    candidates.Add(match);
                    if (candidates.Count > MaxFallbackCandidates)
                    {
                        break;
                    }
                }
            }

            return candidates;
        }

        private static async Task ClearShadedCandidatesAsync(
            Document doc,
            Range chunkRange,
            List<MultiPatternTextMatch> candidates,
            HashSet<int> pluginColors,
            CancellationToken cancellationToken)
        {
            if (candidates == null || candidates.Count == 0)
            {
                return;
            }

            int chunkStart = chunkRange.Start;
            int mixedBudget = MaxFallbackCandidates;
            Stopwatch sliceWatch = Stopwatch.StartNew();
            foreach (MultiPatternTextMatch match in candidates)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int absoluteStart = chunkStart + match.Start;
                Range candidate = doc.Range(absoluteStart, absoluteStart + match.Length);
                int color = GetBackgroundColor(candidate);
                if (pluginColors.Contains(color))
                {
                    if (DocumentScanContext.RangeTextMatches(candidate, match.Term))
                        ClearPluginRangeTrace(candidate, pluginColors);
                }
                else if (color == (int)WdConstants.wdUndefined && match.Length > 1 &&
                    DocumentScanContext.RangeTextMatches(candidate, match.Term))
                {
                    if (match.Length > mixedBudget)
                        throw new InvalidOperationException("混合底纹超过检查上限。");
                    mixedBudget -= match.Length;
                    await ClearPluginShadingByCharacterAsync(candidate, pluginColors, cancellationToken);
                }

                if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    await YieldToWordAsync(cancellationToken);
                    sliceWatch.Restart();
                }
            }
        }

        private static async Task ClearPluginShadingByCharacterAsync(
            Range range,
            HashSet<int> pluginColors,
            CancellationToken cancellationToken)
        {
            Characters characters = range.Characters;
            int count = characters.Count;
            Stopwatch sliceWatch = Stopwatch.StartNew();
            for (int i = 1; i <= count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Range characterRange = characters[i].Duplicate;
                if (pluginColors.Contains(GetBackgroundColor(characterRange)))
                {
                    ClearPluginRangeTrace(characterRange, pluginColors);
                }

                if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    await YieldToWordAsync(cancellationToken);
                    sliceWatch.Restart();
                }
            }
        }

        private static bool ContainsAnyFillToken(string xml, HashSet<string> fillTokens)
        {
            if (string.IsNullOrEmpty(xml))
            {
                return false;
            }

            foreach (string token in fillTokens)
            {
                if (xml.IndexOf("fill=\"" + token + "\"", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }

            return false;
        }

        private sealed class ShadedRunIndex
        {
            public string Text;
            public readonly List<MultiPatternTextMatch> Runs = new List<MultiPatternTextMatch>();
        }

        private static ShadedRunIndex ReadShadedRuns(string xml, HashSet<string> fills, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!ContainsAnyFillToken(xml, fills)) return null;
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var body = XDocument.Parse(xml, LoadOptions.PreserveWhitespace).Descendants(w + "body").First();
            var plan = new ShadedRunIndex();
            var text = new StringBuilder();
            string previousFill = null;
            foreach (var p in body.Descendants(w + "p"))
            {
                token.ThrowIfCancellationRequested();
                foreach (var run in p.Descendants(w + "r"))
                {
                    token.ThrowIfCancellationRequested();
                    int start = text.Length;
                    foreach (var n in run.Elements())
                    {
                        if (n.Name == w + "t") text.Append(n.Value);
                        else if (n.Name == w + "tab") text.Append('\t');
                        else if (n.Name == w + "br" || n.Name == w + "cr") text.Append('\v');
                        else if (n.Name == w + "noBreakHyphen") text.Append('\u2011');
                        else if (n.Name == w + "softHyphen") text.Append('\u00ad');
                    }
                    string fill = (string)run.Element(w + "rPr")?.Element(w + "shd")?.Attribute(w + "fill");
                    if (start == text.Length || fill == null || !fills.Contains(fill)) continue;
                    var previous = plan.Runs.Count == 0 ? null : plan.Runs[plan.Runs.Count - 1];
                    if (previous != null && previous.Start + previous.Length == start &&
                        string.Equals(previousFill, fill, StringComparison.OrdinalIgnoreCase))
                        previous.Length += text.Length - start;
                    else plan.Runs.Add(new MultiPatternTextMatch { Start = start, Length = text.Length - start });
                    previousFill = fill;
                }
                text.Append('\r');
            }
            plan.Text = text.ToString();
            foreach (var match in plan.Runs) match.Term = plan.Text.Substring(match.Start, match.Length);
            return plan;
        }

        private static string WdColorToOpenXmlFill(int color)
        {
            int red = color & 0xFF;
            int green = (color >> 8) & 0xFF;
            int blue = (color >> 16) & 0xFF;
            return string.Format("{0:X2}{1:X2}{2:X2}", red, green, blue);
        }

        private static async Task ClearManualHighlightsAsync(
            Document doc,
            CancellationToken cancellationToken)
        {
            Range content = doc.Content;
            int start = content.Start;
            int end = content.End;
            const int chunkSize = 16384;
            for (int chunkStart = start; chunkStart < end; chunkStart += chunkSize)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Range chunk = doc.Range(chunkStart, Math.Min(end, chunkStart + chunkSize));
                chunk.HighlightColorIndex = WdColorIndex.wdNoHighlight;
                await YieldToWordAsync(cancellationToken);
            }
        }

        private static int GetBackgroundColor(Range range)
        {
            try
            {
                return (int)range.Shading.BackgroundPatternColor;
            }
            catch
            {
                return (int)WdColor.wdColorAutomatic;
            }
        }

        private static HashSet<int> GetBookmarkShadingColors(string moduleType)
        {
            var colors = GetPluginShadingColors(moduleType);
            // One-off keyword colors are never saved to settings. Only recognize
            // these additional fills on tracked bookmarks, not on arbitrary text.
            if (string.Equals(moduleType, "keyword", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase))
            {
                foreach (string preset in new[] { KeywordYellow, KeywordGreen, KeywordCyan, KeywordPink })
                    colors.Add((int)SettingsManager.HexToWdColor(preset));
            }
            return colors;
        }

        private static HashSet<int> GetPluginShadingColors(string moduleType)
        {
            var colors = new HashSet<int>();
            AddPluginShadingColors(colors, SettingsManager.Current.Colors, moduleType);
            // Also recognize the factory palette so old markers remain removable
            // after the user changes a module color in settings.
            AddPluginShadingColors(colors, new PluginSettings().Colors, moduleType);
            colors.Remove((int)WdColor.wdColorAutomatic);
            colors.Remove((int)WdConstants.wdUndefined);
            return colors;
        }

        private static void AddPluginShadingColors(
            HashSet<int> colors,
            IDictionary<string, string> palette,
            string moduleType)
        {
            if (palette == null)
            {
                return;
            }

            bool allModules = string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, string> entry in palette)
            {
                if (!allModules && !string.Equals(entry.Key, moduleType, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                colors.Add((int)SettingsManager.HexToWdColor(entry.Value));
                colors.Add((int)SettingsManager.GetFadedColor(entry.Value));
            }
        }

        private static async Task YieldToWordAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await System.Windows.Threading.Dispatcher.Yield(
                System.Windows.Threading.DispatcherPriority.Background);
            cancellationToken.ThrowIfCancellationRequested();
        }

        private static void ClearPluginComments(Document doc)
        {
            for (int i = doc.Comments.Count; i >= 1; i--)
            {
                try
                {
                    Comment comment = doc.Comments[i];
                    string commentText = comment.Range.Text ?? string.Empty;
                    if (IsLegacyComment(comment, commentText))
                    {
                        ClearPluginRangeTrace(comment.Scope);
                        comment.Delete();
                    }
                }
                catch
                {
                }
            }
        }

        internal static void ClearPluginRangeTrace(Range range) => ClearPluginRangeTrace(range, GetPluginShadingColors("all"));

        private static void ClearPluginRangeTrace(Range range, HashSet<int> colors)
        {
            if (range == null)
            {
                return;
            }

            // A tracked bookmark can survive manual changes to the fill. Do not
            // remove an author's newer shade or a mixed range on bookmark cleanup.
            var shading = range.Shading;
            if (colors.Contains((int)shading.BackgroundPatternColor))
                shading.BackgroundPatternColor = WdColor.wdColorAutomatic;

            // User highlights and plugin shading are independent Word channels.
            if (SettingsManager.IsRuleEnabled("global", "preserve_user_highlights")) return;
            try
            {
                range.HighlightColorIndex = WdColorIndex.wdNoHighlight;
            }
            catch
            {
            }
        }
    }
}

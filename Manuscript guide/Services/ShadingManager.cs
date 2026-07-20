using System;
using System.Collections.Generic;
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

        public static Task ClearModuleShadingAsync(Document doc, string moduleType, CancellationToken cancellationToken)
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
            if (recoverOrphanShading)
            {
                await ClearOrphanPluginShadingAsync(doc, moduleType, cancellationToken);
                if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase) &&
                    !SettingsManager.IsRuleEnabled("global", "preserve_user_highlights"))
                {
                    await ClearManualHighlightsAsync(doc, cancellationToken);
                }
            }

            if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase))
            {
                await ClearPluginCommentsAsync(doc, cancellationToken);
                CorrectionTracker.Instance.Clear(doc);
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

            var targets = new List<Bookmark>();
            foreach (Bookmark bookmark in doc.Bookmarks)
            {
                try
                {
                    if (bookmark.Name.StartsWith(modulePrefix, StringComparison.OrdinalIgnoreCase))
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

                    ClearPluginRangeTrace(bookmark.Range);
                    bookmark.Delete();
                }
                catch
                {
                }
            }
        }

        /// <summary>
        /// Enumerates the Word bookmark collection once, stores only names, and
        /// clears in short cooperative batches. Plugin-owned shading can safely
        /// be removed without rebuilding protection metadata for every marker.
        /// </summary>
        private static async Task ClearPluginBookmarksAsync(
            Document doc,
            string moduleType,
            CancellationToken cancellationToken)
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
            var names = new List<string>();

            int count = doc.Bookmarks.Count;
            for (int i = 1; i <= count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    string name = doc.Bookmarks[i].Name;
                    bool matches = name.StartsWith(modulePrefix, StringComparison.OrdinalIgnoreCase);
                    bool protectedMarker = name.StartsWith(protectedPrefix, StringComparison.OrdinalIgnoreCase);
                    if (matches && (allowProtectedClear || !protectedMarker))
                    {
                        names.Add(name);
                    }
                }
                catch
                {
                }

                if ((i & 63) == 0)
                {
                    await YieldToWordAsync(cancellationToken);
                }
            }

            for (int i = 0; i < names.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    string name = names[i];
                    if (doc.Bookmarks.Exists(name))
                    {
                        Bookmark bookmark = doc.Bookmarks[name];
                        ClearPluginRangeTrace(bookmark.Range);
                        bookmark.Delete();
                    }
                }
                catch
                {
                }

                if ((i & 31) == 31)
                {
                    await YieldToWordAsync(cancellationToken);
                }
            }

            var remaining = new List<string>();
            foreach (string name in names)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    if (doc.Bookmarks.Exists(name))
                    {
                        remaining.Add(name);
                    }
                }
                catch
                {
                    remaining.Add(name);
                }
            }

            if (remaining.Count > 0)
            {
                throw new InvalidOperationException(
                    "仍有 " + remaining.Count + " 个插件书签未能清除，请保存文档并重试。");
            }
        }

        private static async Task ClearPluginCommentsAsync(Document doc, CancellationToken cancellationToken)
        {
            for (int i = doc.Comments.Count; i >= 1; i--)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    Comment comment = doc.Comments[i];
                    string commentText = comment.Range.Text ?? string.Empty;
                    if (commentText.StartsWith(CommentPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        ClearPluginRangeTrace(comment.Scope);
                        comment.Delete();
                    }
                }
                catch
                {
                }

                if ((i & 31) == 0)
                {
                    await YieldToWordAsync(cancellationToken);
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
            const int chunkSize = 65536;

            for (int chunkStart = contentStart; chunkStart < contentEnd; chunkStart += chunkSize)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    int chunkEnd = Math.Min(contentEnd, chunkStart + chunkSize);
                    Range chunkRange = doc.Range(chunkStart, chunkEnd);
                    string chunkXml = chunkRange.WordOpenXML;
                    if (ContainsAnyFillToken(chunkXml, pluginFillTokens))
                    {
                        HashSet<string> shadedTerms = ExtractShadedTerms(chunkXml, pluginFillTokens);
                        await ClearShadedTermOccurrencesAsync(
                            doc,
                            chunkRange,
                            shadedTerms,
                            pluginColors,
                            cancellationToken);
                    }
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch
                {
                    // A malformed story/table range must not prevent the rest of
                    // the document from being cleaned.
                }

                await YieldToWordAsync(cancellationToken);
            }
        }

        private static async Task ClearShadedTermOccurrencesAsync(
            Document doc,
            Range chunkRange,
            HashSet<string> shadedTerms,
            HashSet<int> pluginColors,
            CancellationToken cancellationToken)
        {
            if (shadedTerms == null || shadedTerms.Count == 0)
            {
                return;
            }

            string chunkText = chunkRange.Text ?? string.Empty;
            int inspected = 0;
            foreach (string term in shadedTerms.OrderByDescending(value => value.Length))
            {
                int searchIndex = 0;
                while (searchIndex < chunkText.Length)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int matchIndex = chunkText.IndexOf(term, searchIndex, StringComparison.Ordinal);
                    if (matchIndex < 0)
                    {
                        break;
                    }

                    int absoluteStart = chunkRange.Start + matchIndex;
                    Range candidate = doc.Range(absoluteStart, absoluteStart + term.Length);
                    int color = GetBackgroundColor(candidate);
                    if (pluginColors.Contains(color))
                    {
                        ClearPluginRangeTrace(candidate);
                    }
                    else if (color == (int)WdColor.wdColorAutomatic || color == (int)WdConstants.wdUndefined)
                    {
                        ClearPluginShadingByCharacter(candidate, pluginColors, cancellationToken);
                    }

                    searchIndex = matchIndex + Math.Max(1, term.Length);
                    inspected++;
                    if ((inspected & 63) == 0)
                    {
                        await YieldToWordAsync(cancellationToken);
                    }
                }
            }
        }

        private static void ClearPluginShadingByCharacter(
            Range range,
            HashSet<int> pluginColors,
            CancellationToken cancellationToken)
        {
            Characters characters = range.Characters;
            int count = characters.Count;
            for (int i = 1; i <= count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Range characterRange = characters[i].Duplicate;
                if (pluginColors.Contains(GetBackgroundColor(characterRange)))
                {
                    ClearPluginRangeTrace(characterRange);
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

        private static HashSet<string> ExtractShadedTerms(
            string xml,
            HashSet<string> pluginFillTokens)
        {
            var terms = new HashSet<string>(StringComparer.Ordinal);
            if (string.IsNullOrEmpty(xml))
            {
                return terms;
            }

            XDocument document = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);
            XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            foreach (XElement paragraph in document.Descendants(word + "p"))
            {
                var current = new StringBuilder();
                foreach (XElement run in paragraph.Descendants(word + "r"))
                {
                    XElement shading = run.Descendants(word + "shd").FirstOrDefault();
                    string fill = shading == null ? null : (string)shading.Attribute(word + "fill");
                    bool isPluginShading = !string.IsNullOrEmpty(fill) && pluginFillTokens.Contains(fill);
                    if (!isPluginShading)
                    {
                        AddShadedTerm(terms, current);
                        continue;
                    }

                    foreach (XElement node in run.Descendants())
                    {
                        if (node.Name == word + "t")
                        {
                            current.Append(node.Value);
                        }
                        else if (node.Name == word + "tab")
                        {
                            current.Append('\t');
                        }
                        else if (node.Name == word + "br" || node.Name == word + "cr")
                        {
                            current.Append('\v');
                        }
                        else if (node.Name == word + "noBreakHyphen")
                        {
                            current.Append('\u2011');
                        }
                        else if (node.Name == word + "softHyphen")
                        {
                            current.Append('\u00AD');
                        }
                    }
                }

                AddShadedTerm(terms, current);
            }

            return terms;
        }

        private static void AddShadedTerm(HashSet<string> terms, StringBuilder builder)
        {
            if (builder.Length == 0)
            {
                return;
            }

            string value = builder.ToString();
            builder.Clear();
            if (!string.IsNullOrWhiteSpace(value))
            {
                terms.Add(value);
            }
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
            const int chunkSize = 65536;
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
            await Task.Yield();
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
                    if (commentText.StartsWith(CommentPrefix, StringComparison.OrdinalIgnoreCase))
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

        internal static void ClearPluginRangeTrace(Range range)
        {
            if (range == null)
            {
                return;
            }

            // A corrected token can contain multiple Word runs (for example,
            // WSe + a native subscript 2). Reset the complete shading object,
            // not just its fill color, so every formatted run loses the marker.
            try
            {
                range.Shading.Texture = WdTextureIndex.wdTextureNone;
                range.Shading.ForegroundPatternColor = WdColor.wdColorAutomatic;
                range.Shading.BackgroundPatternColor = WdColor.wdColorAutomatic;
            }
            catch
            {
            }

            // Older builds and interrupted operations may have used Word's
            // highlight channel. This is safe here because the range is known
            // to be plugin-owned (bookmark/comment or verified plugin color).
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

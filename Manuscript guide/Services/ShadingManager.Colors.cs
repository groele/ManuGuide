using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Office.Interop.Word;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static partial class ShadingManager
    {
        // A cleanup of all modules must still use the palette of the writer.
        // Resolve once per prefix, not once per bookmark, even for dense markings.
        private sealed class BookmarkPalette
        {
            private readonly Dictionary<string, HashSet<int>> byPrefix =
                new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);
            internal readonly HashSet<int> All = GetBookmarkShadingColors("all");

            internal HashSet<int> ForName(string name)
            {
                string prefix = name.Substring(0, name.LastIndexOf('_') + 1);
                if (!byPrefix.TryGetValue(prefix, out var colors))
                {
                    string module = DiagnosticModuleRegistry.AllModules.Select(m => m.ModuleType)
                        .Concat(new[] { "keyword", "protected" })
                        .FirstOrDefault(m => string.Equals(CorrectionTracker.GetBookmarkPrefixForModule(m),
                            prefix, StringComparison.OrdinalIgnoreCase));
                    // Old unqualified bookmarks cannot prove a fill's origin.
                    colors = module == null ? new HashSet<int>() : GetBookmarkShadingColors(module);
                    byPrefix.Add(prefix, colors);
                }
                return colors;
            }
        }

        internal static bool TryClearIssueBookmark(Document doc, string name, string moduleType,
            int expectedStart, string expectedText, Range range)
        {
            if (!IsPluginBookmark(name) || !name.StartsWith(CorrectionTracker.GetBookmarkPrefixForModule(moduleType),
                StringComparison.OrdinalIgnoreCase) ||
                !WordWriteGuard.TryValidateTarget(doc, range, expectedStart, expectedText, out _)) return false;
            var bookmark = doc.Bookmarks[name];
            var live = bookmark.Range;
            if (live.StoryType != WdStoryType.wdMainTextStory || live.Start != expectedStart ||
                live.End != expectedStart + expectedText.Length || live.Text != expectedText) return false;
            return ClearTrackedBookmark(bookmark, name, new BookmarkPalette(), null);
        }

        private static bool ClearTrackedBookmark(Bookmark bookmark, string name, BookmarkPalette palette,
            CleanupReporter report, CancellationToken cancellationToken = default(CancellationToken))
        {
            var range = bookmark.Range;
            var owned = palette.ForName(name);
            int color = ClearPluginRangeTrace(range, owned, requireMatchingShade: true, cancellationToken: cancellationToken);
            if (color != (int)WdColor.wdColorAutomatic && !owned.Contains(color))
            {
                // Keep an anchor for mixed fills and for a different module's
                // palette. Do not infer ownership from colour alone.
                bool retain = color == (int)WdConstants.wdUndefined || palette.All.Contains(color);
                report?.Preserve(retain);
                if (retain) return false;
            }
            bookmark.Delete();
            return true;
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
            return offset == 7 && ModuleBookmarkPrefixes.Contains(name.Substring(0, offset));
        }

        internal static bool CanMarkRange(Range range)
        {
            return range != null && TryReadUniformFill(range, out var fill) && fill == WdColor.wdColorAutomatic;
        }

        // Word can return the FIRST character's fill for a mixed range, even
        // when the last character has the same fill and the middle is different.
        // One OOXML read checks all characters, including short runs. Reject
        // partial coverage (fields, paragraph marks or unknown XML nodes).
        internal static bool TryReadUniformFill(Range range, out WdColor fill)
        {
            return TryReadUniformFill(range, range.Shading, CancellationToken.None, out fill);
        }

        private static bool TryReadUniformFill(Range range, Shading shading, CancellationToken token, out WdColor fill)
        {
            fill = shading.BackgroundPatternColor;
            if ((int)fill == (int)WdConstants.wdUndefined) return false;
            int start = range.Start, end = range.End;
            int length = end - start;
            if (length <= 0 || length > 16384) return false;
            if (length == 1) return true;
            token.ThrowIfCancellationRequested();
            // Exporting WordOpenXML ends Word's custom undo record, even
            // though it is a read. Verify every character natively during
            // an edit, so the bookmark, text and fill undo together.
            if (range.Application.UndoRecord.IsRecordingCustomRecord)
                return AllCharactersMatch(range, start, end, fill, token);
            string xml = range.WordOpenXML;
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(xml)) return false;
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            string expected = fill == WdColor.wdColorAutomatic ? "auto" : WdColorToOpenXmlFill((int)fill);
            // Only materialize the selected body. Word also serializes unrelated
            // styles, fonts, settings and themes in every Flat OPC package.
            XElement body;
            using (var reader = XmlReader.Create(new StringReader(xml)))
            {
                if (!reader.ReadToFollowing("body", w.NamespaceName)) return false;
                using (var subtree = reader.ReadSubtree()) body = XElement.Load(subtree, LoadOptions.PreserveWhitespace);
            }
            int covered = 0;
            foreach (var run in body.Descendants(w + "r"))
            {
                token.ThrowIfCancellationRequested();
                int count = 0;
                foreach (var node in run.Elements())
                {
                    if (node.Name == w + "t") count += node.Value.Length;
                    else if (node.Name == w + "tab" || node.Name == w + "br" || node.Name == w + "cr" ||
                        node.Name == w + "noBreakHyphen" || node.Name == w + "softHyphen") count++;
                }
                if (count == 0) continue;
                var runShading = run.Element(w + "rPr")?.Element(w + "shd");
                string actual = (string)runShading?.Attribute(w + "fill") ?? "auto";
                if (!string.Equals(expected, actual, StringComparison.OrdinalIgnoreCase)) return false;
                covered += count;
            }
            if (covered == length) return true;

            // WordOpenXML can silently drop a trailing space after a correction
            // ("e " is exported as "e"). Never infer the missing fill. For
            // short plain tokens verify every character directly in Word.
            if (covered > length || length > 32) return false;
            string text = range.Text;
            if (text == null || text.Length != length ||
                (text[length - 1] != ' ' && text[length - 1] != '\u00a0' && text[0] != ' ' && text[0] != '\u00a0') ||
                text.Any(char.IsControl) || range.Fields.Count != 0 || range.OMaths.Count != 0 ||
                range.InlineShapes.Count != 0) return false;
            return AllCharactersMatch(range, start, end, fill, token);
        }

        private static bool AllCharactersMatch(Range range, int start, int end, WdColor fill, CancellationToken token)
        {
            var probe = range.Duplicate;
            for (int i = start; i < end; i++)
            {
                token.ThrowIfCancellationRequested();
                probe.SetRange(i, i + 1);
                if (probe.Shading.BackgroundPatternColor != fill) return false;
            }
            return true;
        }

        private static string WdColorToOpenXmlFill(int color)
        {
            int red = color & 0xFF;
            int green = (color >> 8) & 0xFF;
            int blue = (color >> 16) & 0xFF;
            return string.Format("{0:X2}{1:X2}{2:X2}", red, green, blue);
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

        internal static void ClearPluginRangeTrace(Range range) => ClearPluginRangeTrace(range, GetPluginShadingColors("all"));
    }
}

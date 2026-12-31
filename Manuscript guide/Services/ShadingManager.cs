using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.IO;
using System.Xml;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using Microsoft.Office.Interop.Word;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    internal sealed class CleanupProgress
    {
        internal CleanupProgress(string stage, int processed, int total, int bookmarks,
            int preservedShading = 0, int retainedBookmarks = 0)
        {
            Stage = stage;
            Processed = processed;
            Total = total;
            RemovedBookmarks = bookmarks;
            PreservedShading = preservedShading;
            RetainedBookmarks = retainedBookmarks;
        }

        public string Stage { get; }
        public int Processed { get; }
        public int Total { get; }
        public int RemovedBookmarks { get; }
        public int PreservedShading { get; }
        public int RetainedBookmarks { get; }
    }

    public static class ShadingManager
    {
        // All calls occur on the owning STA, outside of XML/regex worker tasks.
        // Only send immutable snapshots at phase transitions and dispatcher yields.
        private sealed class CleanupReporter
        {
            private readonly IProgress<CleanupProgress> sink;
            private string stage;
            private int total;
            private CleanupProgress last;
            public int Processed, Bookmarks, PreservedShading, RetainedBookmarks;

            internal void Preserve(bool keepBookmark)
            {
                PreservedShading++;
                if (!keepBookmark) return;
                RetainedBookmarks++;
            }
            internal bool Enabled => sink != null;

            internal CleanupReporter(IProgress<CleanupProgress> sink) { this.sink = sink; }

            internal void Start(string phase, int size)
            {
                stage = phase;
                total = size;
                Processed = 0;
                Publish();
            }

            internal void Publish()
            {
                if (stage == null || sink == null) return;
                int count = Math.Min(Processed, total);
                if (last != null && last.Stage == stage && last.Processed == count && last.Total == total &&
                    last.RemovedBookmarks == Bookmarks &&
                    last.PreservedShading == PreservedShading && last.RetainedBookmarks == RetainedBookmarks) return;
                last = new CleanupProgress(stage, count, total, Bookmarks, PreservedShading, RetainedBookmarks);
                sink.Report(last);
            }
        }

        private const string BookmarkPrefix = "mg_";
        private const int UiSliceBudgetMilliseconds = 32;
        internal const string KeywordYellow = "#FFFF33";
        internal const string KeywordGreen = "#5CFF5C";
        internal const string KeywordCyan = "#00E5E5";
        internal const string KeywordPink = "#FF66FF";
        // Use the writer's exact prefixes. A bare mg_ prefix or a user-created
        // three-letter category is not sufficient proof of bookmark ownership.
        private static readonly HashSet<string> ModuleBookmarkPrefixes = new HashSet<string>(
            DiagnosticModuleRegistry.AllModules.Select(module => module.ModuleType)
                .Concat(new[] { "keyword", "protected" })
                .Select(CorrectionTracker.GetBookmarkPrefixForModule), StringComparer.OrdinalIgnoreCase);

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

        public static Task ClearPluginTracesAsync(Document doc, string moduleType,
            CancellationToken cancellationToken) =>
            ClearPluginTracesAsync(doc, moduleType, cancellationToken, null);

        internal static async Task<int> ClearPluginTracesAsync(Document doc, string moduleType,
            CancellationToken cancellationToken, IProgress<CleanupProgress> progress)
        {
            var report = new CleanupReporter(progress);
            bool all = string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase);
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                await ClearPluginBookmarksAsync(doc, moduleType, cancellationToken, report);
                if (all) CorrectionTracker.Instance.Clear(doc);
                cancellationToken.ThrowIfCancellationRequested();
                report.Start("完成", 0);
                return report.Bookmarks;
            }
            catch
            {
                // Cancellation and failures can occur between two normal time slices.
                report.Publish();
                throw;
            }
        }

        public static void ClearPluginTraces(Document doc, string moduleType)
        {
            ClearPluginBookmarks(doc, moduleType);

            if (moduleType == "all")
            {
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

            var palette = new BookmarkPalette();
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

                    ClearTrackedBookmark(bookmark, bookmark.Name, palette, null);
                }
                catch
                {
                }
            }
        }

        // Word can return all visible bookmark names in a single call. It does
        // not always include hidden markers or bookmarks in other stories.
        // Accept a complete, unambiguous listing only. No ranges or formatting
        // values from this snapshot are ever used when writing to the document.
        private static string[] TryReadBookmarkNames(Document doc, int count, CancellationToken token)
        {
            if (count < 16) return null;
            try
            {
                object kind = WdReferenceType.wdRefTypeBookmark;
                object result = doc.GetCrossReferenceItems(ref kind);
                if (!(result is Array array) || array.Rank != 1 || array.Length != count) return null;
                var names = new string[count];
                var unique = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int index = 0;
                foreach (object value in array)
                {
                    token.ThrowIfCancellationRequested();
                    if (!(value is string name) || string.IsNullOrWhiteSpace(name) ||
                        name.Length > 40 || !unique.Add(name)) return null;
                    names[index++] = name;
                }
                return names;
            }
            catch (System.Runtime.InteropServices.COMException) { return null; }
            catch (System.Runtime.InteropServices.SafeArrayTypeMismatchException) { return null; }
            catch (System.Runtime.InteropServices.SafeArrayRankMismatchException) { return null; }
        }

        // Count successful deletions during the same pass. Each candidate is
        // resolved against the live collection after any dispatcher yield.
        private static async Task<int> ClearPluginBookmarksAsync(
            Document doc, string moduleType, CancellationToken cancellationToken, CleanupReporter report = null)
        {
            if (doc == null) return 0;
            cancellationToken.ThrowIfCancellationRequested();
            var bookmarks = doc.Bookmarks;
            int count = bookmarks.Count;
            if (count == 0) { report?.Start("清理书签", 0); return 0; }
            if (count >= 16 && report?.Enabled == true)
            {
                report.Start("筛选书签", count);
                await YieldToWordAsync(cancellationToken);
            }
            string modulePrefix = string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase)
                ? BookmarkPrefix : CorrectionTracker.GetBookmarkPrefixForModule(moduleType);
            bool allowProtectedClear =
                string.Equals(moduleType, "protected", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase);
            string protectedPrefix = CorrectionTracker.GetBookmarkPrefixForModule("protected");
            var names = TryReadBookmarkNames(doc, count, cancellationToken);
            if (names != null)
            {
                // Name lookups cost more than integer indexing in Word. Keep the
                // existing reverse pass when nearly all marks need live edits.
                int selected = 0;
                foreach (string name in names)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (ShouldClearBookmark(name, modulePrefix, allowProtectedClear, protectedPrefix))
                        names[selected++] = name;
                }
                if (report != null)
                {
                    report.Processed = count;
                    report.Publish();
                    cancellationToken.ThrowIfCancellationRequested();
                }
                if (selected == 0) return 0;
                if (selected >= count - count / 4) names = null;
                else count = selected;
            }
            var palette = new BookmarkPalette();
            report?.Start("清理书签", count);
            int removed = 0, failures = 0;
            var slice = Stopwatch.StartNew();
            for (int i = count; i >= 1; i--)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    if (names == null)
                    {
                        int liveCount = bookmarks.Count;
                        if (i > liveCount) { i = liveCount + 1; continue; }
                    }
                    Bookmark bookmark = names == null ? bookmarks[i] : null;
                    string name = names == null ? bookmark.Name : names[i - 1];
                    if (ShouldClearBookmark(name, modulePrefix, allowProtectedClear, protectedPrefix))
                    {
                        if (names != null)
                        {
                            if (!bookmarks.Exists(name)) continue;
                            bookmark = bookmarks[name];
                        }
                        bool isProtectedMarker = name.StartsWith(protectedPrefix, StringComparison.OrdinalIgnoreCase);
                        if (!allowProtectedClear && !isProtectedMarker && ProtectedRangeService.IsRangeProtected(bookmark.Range))
                        {
                            continue;
                        }
                        if (ClearTrackedBookmark(bookmark, name, palette, report, cancellationToken))
                        {
                            removed++;
                            if (report != null) report.Bookmarks = removed;
                        }
                    }
                }
                catch (System.Runtime.InteropServices.COMException) { failures++; }
                if (report != null) report.Processed = count - i + 1;
                if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds ||
                    (report?.Enabled == true && (count - i + 1) % 32 == 0))
                {
                    report?.Publish();
                    await YieldToWordAsync(cancellationToken);
                    slice.Restart();
                }
            }
            report?.Publish();
            cancellationToken.ThrowIfCancellationRequested();
            if (failures != 0)
                throw new InvalidOperationException("有 " + failures + " 个书签无法检查或清除，请重试。");
            return removed;
        }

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

        private static int ClearPluginRangeTrace(Range range, HashSet<int> colors, bool requireMatchingShade = false,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            if (range == null) return (int)WdColor.wdColorAutomatic;

            // A tracked bookmark can survive manual changes to the fill. Do not
            // remove an author's newer shade or a mixed range on bookmark cleanup.
            Shading shading = range.Shading;
            bool uniform = TryReadUniformFill(range, shading, cancellationToken, out var fill);
            // Finish the paired shade/bookmark mutation without another yield
            // once it has started. Before that point cancellation is harmless.
            cancellationToken.ThrowIfCancellationRequested();
            if (!uniform) return (int)WdConstants.wdUndefined;
            int color = (int)fill;
            if (colors.Contains(color))
                shading.BackgroundPatternColor = WdColor.wdColorAutomatic;
            else if (requireMatchingShade) return color;

            // User highlights and plugin shading are independent Word channels.
            if (SettingsManager.IsRuleEnabled("global", "preserve_user_highlights")) return color;
            try
            {
                range.HighlightColorIndex = WdColorIndex.wdNoHighlight;
            }
            catch
            {
            }
            return color;
        }
    }
}

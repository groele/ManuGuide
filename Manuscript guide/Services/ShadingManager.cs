using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Word;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static partial class ShadingManager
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

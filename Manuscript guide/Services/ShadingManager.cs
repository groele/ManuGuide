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
        internal CleanupProgress(string stage, int processed, int total, int bookmarks, int comments,
            int preservedShading = 0, int retainedBookmarks = 0)
        {
            Stage = stage;
            Processed = processed;
            Total = total;
            RemovedBookmarks = bookmarks;
            RemovedComments = comments;
            PreservedShading = preservedShading;
            RetainedBookmarks = retainedBookmarks;
        }

        public string Stage { get; }
        public int Processed { get; }
        public int Total { get; }
        public int RemovedBookmarks { get; }
        public int RemovedComments { get; }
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
            public int Processed, Bookmarks, Comments, PreservedShading, RetainedBookmarks;
            internal readonly Models.FormattingIndex Retained = new Models.FormattingIndex();

            internal void Preserve(Range range, bool keepBookmark)
            {
                PreservedShading++;
                if (!keepBookmark) return;
                RetainedBookmarks++;
                if (range.StoryType == WdStoryType.wdMainTextStory) Retained.AddRange(range.Start, range.End);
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
                    last.RemovedBookmarks == Bookmarks && last.RemovedComments == Comments &&
                    last.PreservedShading == PreservedShading && last.RetainedBookmarks == RetainedBookmarks) return;
                last = new CleanupProgress(stage, count, total, Bookmarks, Comments, PreservedShading, RetainedBookmarks);
                sink.Report(last);
            }
        }

        private const string BookmarkPrefix = "mg_";
        private const string CommentPrefix = "Manuscript Guide";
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
            CancellationToken cancellationToken, bool recoverOrphanShading = false) =>
            ClearPluginTracesAsync(doc, moduleType, cancellationToken, recoverOrphanShading, null);

        internal static async Task<int> ClearPluginTracesAsync(Document doc, string moduleType,
            CancellationToken cancellationToken, bool recoverOrphanShading, IProgress<CleanupProgress> progress)
        {
            var report = new CleanupReporter(progress);
            bool all = string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase);
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                await ClearPluginBookmarksAsync(doc, moduleType, cancellationToken, report);
                if (all)
                {
                    await ClearPluginCommentsAsync(doc, cancellationToken, report);
                    CorrectionTracker.Instance.Clear(doc);
                }
                if (recoverOrphanShading)
                {
                    await IndexSurvivingBookmarksAsync(doc, cancellationToken, report);
                    await ClearOrphanPluginShadingAsync(doc, moduleType, cancellationToken, report);
                    if (all && !SettingsManager.IsRuleEnabled("global", "preserve_user_highlights"))
                        await ClearManualHighlightsAsync(doc, cancellationToken, report);
                }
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
                    Bookmark bookmark = names == null ? bookmarks[i] : null;
                    string name = names == null ? bookmark.Name : names[i - 1];
                    if (ShouldClearBookmark(name, modulePrefix, allowProtectedClear, protectedPrefix))
                    {
                        if (names != null) bookmark = bookmarks[name];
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
                // palette. Later orphan recovery must not treat either as unowned.
                bool retain = color == (int)WdConstants.wdUndefined || palette.All.Contains(color);
                report?.Preserve(range, retain);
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
            var probe = range.Duplicate;
            for (int i = start; i < end; i++)
            {
                token.ThrowIfCancellationRequested();
                probe.SetRange(i, i + 1);
                if (probe.Shading.BackgroundPatternColor != fill) return false;
            }
            return true;
        }

        private static bool IsLegacyComment(Comment comment, string text)
        {
            return text.StartsWith(CommentPrefix, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(comment.Author, CommentPrefix, StringComparison.OrdinalIgnoreCase);
        }

        private static async Task ClearPluginCommentsAsync(Document doc, CancellationToken cancellationToken, CleanupReporter report)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var comments = doc.Comments;
            int total = comments.Count, failures = 0;
            report.Start("检查批注", total);
            var sliceWatch = Stopwatch.StartNew();
            for (int i = total; i >= 1; i--)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    Comment comment = comments[i];
                    string commentText = comment.Range.Text ?? string.Empty;
                    if (IsLegacyComment(comment, commentText))
                    {
                        ClearPluginRangeTrace(comment.Scope);
                        comment.Delete();
                        report.Comments++;
                    }
                }
                catch (System.Runtime.InteropServices.COMException) { failures++; }
                report.Processed = total - i + 1;
                if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    report.Publish();
                    await YieldToWordAsync(cancellationToken);
                    sliceWatch.Restart();
                }
            }
            report.Publish();
            cancellationToken.ThrowIfCancellationRequested();
            if (failures != 0)
                throw new InvalidOperationException("有 " + failures + " 条批注无法检查或清除，请重试。");
        }

        // A surviving author marker or another module's bookmark is positive
        // evidence that a same-color run is not a free-standing orphan.
        private static async Task IndexSurvivingBookmarksAsync(Document doc, CancellationToken token, CleanupReporter report)
        {
            token.ThrowIfCancellationRequested();
            var bookmarks = doc.Bookmarks;
            int total = bookmarks.Count;
            if (total > 0) report.Start("核对保留书签", total);
            var slice = Stopwatch.StartNew();
            for (int i = 1; i <= total; ++i)
            {
                token.ThrowIfCancellationRequested();
                var range = bookmarks[i].Range;
                if (range.StoryType == WdStoryType.wdMainTextStory)
                    report.Retained.AddRange(range.Start, range.End);
                report.Processed = i;
                if (slice.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    report.Publish();
                    await YieldToWordAsync(token);
                    slice.Restart();
                }
            }
            if (total != bookmarks.Count) throw new InvalidOperationException("书签已变化，已停止清理旧底纹。");
            report.Retained.SortAndMerge();
            report.Publish();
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
            CancellationToken cancellationToken, CleanupReporter report)
        {
            cancellationToken.ThrowIfCancellationRequested();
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
            report.Start("检查旧底纹", contentEnd - contentStart);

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
                        await ClearShadedCandidatesAsync(chunkRange, candidates,
                            pluginColors, cancellationToken, report, chunkStart - contentStart);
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

                report.Processed = Math.Min(contentEnd, chunkStart + chunkSize) - contentStart;
                report.Publish();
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
            Range chunkRange,
            List<MultiPatternTextMatch> candidates,
            HashSet<int> pluginColors,
            CancellationToken cancellationToken, CleanupReporter report, int offset)
        {
            if (candidates == null || candidates.Count == 0)
            {
                return;
            }

            int chunkStart = chunkRange.Start;
            int mixedBudget = MaxFallbackCandidates;
            Stopwatch sliceWatch = Stopwatch.StartNew();
            // Reposition one private range rather than materializing a new
            // Word COM object for every hit. Never move the user's selection.
            Range candidate = chunkRange.Duplicate;
            foreach (MultiPatternTextMatch match in candidates)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int absoluteStart = chunkStart + match.Start;
                candidate.SetRange(absoluteStart, absoluteStart + match.Length);
                if (!report.Retained.HasAnyFormatting(absoluteStart, absoluteStart + match.Length) &&
                    DocumentScanContext.RangeTextMatches(candidate, match.Term))
                {
                    int color = ClearPluginRangeTrace(candidate, pluginColors, requireMatchingShade: true, cancellationToken: cancellationToken);
                    if (color == (int)WdConstants.wdUndefined && match.Length > 1)
                    {
                        if (match.Length > mixedBudget)
                            throw new InvalidOperationException("混合底纹超过检查上限。");
                        mixedBudget -= match.Length;
                        await ClearPluginShadingByCharacterAsync(candidate, pluginColors, cancellationToken);
                    }
                }

                report.Processed = Math.Max(report.Processed, offset + match.Start + match.Length);
                if (sliceWatch.ElapsedMilliseconds >= UiSliceBudgetMilliseconds)
                {
                    report.Publish();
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
                ClearPluginRangeTrace(characters[i], pluginColors, requireMatchingShade: true, cancellationToken: cancellationToken);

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
            CancellationToken cancellationToken, CleanupReporter report)
        {
            cancellationToken.ThrowIfCancellationRequested();
            Range content = doc.Content;
            int start = content.Start;
            int end = content.End;
            const int chunkSize = 16384;
            report.Start("清理高亮", end - start);
            for (int chunkStart = start; chunkStart < end; chunkStart += chunkSize)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Range chunk = doc.Range(chunkStart, Math.Min(end, chunkStart + chunkSize));
                chunk.HighlightColorIndex = WdColorIndex.wdNoHighlight;
                report.Processed = Math.Min(end, chunkStart + chunkSize) - start;
                report.Publish();
                await YieldToWordAsync(cancellationToken);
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

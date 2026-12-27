using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public class IssueBackup
    {
        public string IssueId { get; set; }
        public string BookmarkName { get; set; }
        public string OriginalText { get; set; }
        internal string AppliedText { get; set; }
        internal int ExpectedStart { get; set; }
        internal List<NativeRun> OriginalRuns { get; set; }
        internal List<NativeRun> AppliedRuns { get; set; }
        internal bool Marked { get; set; }
    }

    // Keep values only. Retaining live Word.Range or Font objects would retain
    // documents, and their positions change after the next edit.
    internal struct NativeRun
    {
        public int Start, Length, Sub, Super, Italic;
    }

    public class CorrectionTracker
    {
        // Key by the live document RCW rather than a path. Save As and closing a
        // document must not leave an old path retaining manuscript text forever.
        private sealed class PendingTarget
        {
            internal int Start;
            internal string Text, Name;
        }

        private sealed class CorrectionHistory
        {
            internal readonly Dictionary<string, IssueBackup> Saved =
                new Dictionary<string, IssueBackup>(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<string, PendingTarget> Pending =
                new Dictionary<string, PendingTarget>(StringComparer.OrdinalIgnoreCase);

            // Rebase only after a verified plugin edit. An externally moved bookmark
            // must never authorize a different occurrence of the same text.
            internal void MoveFollowing(int start, int oldLength, int newLength)
            {
                int delta = newLength - oldLength;
                if (delta == 0) return;
                int end = start + oldLength;
                foreach (var item in Saved.Values)
                    if (item.ExpectedStart >= end) item.ExpectedStart += delta;
                foreach (var item in Pending.Values)
                    if (item.Start >= end) item.Start += delta;
            }
        }

        private ConditionalWeakTable<object, CorrectionHistory> histories = new ConditionalWeakTable<object, CorrectionHistory>();

        private CorrectionHistory History(Document doc) => histories.GetValue(doc, key => new CorrectionHistory());

        public static CorrectionTracker Instance { get; } = new CorrectionTracker();

        private CorrectionTracker() { }

        // Clears all in-memory backups
        public void Clear(Document doc)
        {
            if (doc == null)
            {
                return;
            }

            histories.Remove(doc);
        }

        public void ClearAll()
        {
            histories = new ConditionalWeakTable<object, CorrectionHistory>();
        }

        // Creates a native bookmark for an issue range
        public string CreateBookmark(Document doc, string issueId, Range range, string moduleType = null, bool allowProtected = false)
        {
            if (doc == null || range == null || string.IsNullOrEmpty(issueId)) return null;
            string bookmarkName = CreateBookmarkName(issueId, moduleType);
            try
            {
                if (!ReferenceEquals(range.Document, doc) || range.StoryType != WdStoryType.wdMainTextStory ||
                    (!allowProtected && ProtectedRangeService.IsRangeProtected(range))) return null;
                if (moduleType != "keyword" && moduleType != "protected")
                {
                    var history = History(doc);
                    if (history.Saved.ContainsKey(issueId)) return null;
                    var pending = history.Pending;
                    string text = range.Text;
                    int start = range.Start;
                    if (!IsEditableToken(text) || range.End - start != text.Length) return null;
                    if (pending.TryGetValue(issueId, out var original))
                    {
                        if (original.Text != text || original.Start != start || original.Name != bookmarkName) return null;
                    }
                    else if (pending.Count >= DocumentScanContext.MaxIssuesPerScan) return null;
                    doc.Bookmarks.Add(bookmarkName, range);
                    pending[issueId] = new PendingTarget { Start = start, Text = text, Name = bookmarkName };
                }
                else doc.Bookmarks.Add(bookmarkName, range);
                return bookmarkName;
            }
            catch
            {
                return null;
            }
        }

        public string FindBookmarkName(Document doc, string issueId, string moduleType = null)
        {
            if (!string.IsNullOrEmpty(moduleType))
            {
                string expectedName = CreateBookmarkName(issueId, moduleType);
                if (doc.Bookmarks.Exists(expectedName))
                {
                    return expectedName;
                }
            }

            string normalizedIssueId = issueId.Replace("-", "_");
            string legacyName = "mg_" + normalizedIssueId;
            if (doc.Bookmarks.Exists(legacyName))
            {
                return legacyName;
            }

            // Resolve legacy names with a fixed set of direct lookups. A missing
            // bookmark must never trigger a synchronous scan of the Word collection.
            string compactName = CreateBookmarkName(issueId, null);
            if (doc.Bookmarks.Exists(compactName)) return compactName;
            if (!string.IsNullOrEmpty(moduleType))
            {
                string legacyModule = GetBookmarkPrefixForModule(moduleType) + normalizedIssueId;
                if (legacyModule.Length <= 40 && doc.Bookmarks.Exists(legacyModule)) return legacyModule;
            }
            return legacyName;
        }

        public static string CreateBookmarkName(string issueId, string moduleType)
        {
            string normalizedIssueId = issueId.Replace("-", "");
            if (string.IsNullOrEmpty(moduleType))
            {
                return "mg_" + normalizedIssueId;
            }

            return GetBookmarkPrefixForModule(moduleType) + normalizedIssueId;
        }

        public static string GetBookmarkPrefixForModule(string moduleType)
        {
            if (string.IsNullOrEmpty(moduleType))
            {
                return "mg_";
            }

            string shortModule = moduleType.Length <= 3 ? moduleType : moduleType.Substring(0, 3);
            return "mg_" + shortModule + "_";
        }

        public bool ExecuteTextCorrection(Document doc, string issueId, string moduleType, string newText)
        {
            return ExecuteCorrection(doc, issueId, moduleType, newText);
        }

        private static bool IsEditableToken(string text)
        {
            if (string.IsNullOrEmpty(text) || text.Length > 512) return false;
            foreach (char c in text)
                if (char.IsSurrogate(c) || (char.IsControl(c) && c != '\t')) return false;
            return true;
        }

        // Split only when Word reports mixed attributes. Never write wdUndefined
        // back as a font flag. Bound the work for pathological alternating text.
        private static List<NativeRun> CaptureRuns(Document doc, int origin, Range range, int length)
        {
            var runs = new List<NativeRun>();
            Capture(0, length, range);
            return runs;

            void Capture(int offset, int count, Range part)
            {
                if (runs.Count >= 32) throw new InvalidOperationException("目标格式过于复杂。");
                Font font = part.Font;
                var run = new NativeRun
                {
                    Start = offset, Length = count,
                    Sub = font.Subscript, Super = font.Superscript, Italic = font.Italic
                };
                if (run.Sub == (int)WdConstants.wdUndefined || run.Super == (int)WdConstants.wdUndefined ||
                    run.Italic == (int)WdConstants.wdUndefined)
                {
                    if (count < 2) throw new InvalidOperationException("无法确认字符格式。");
                    int left = count / 2, mid = origin + offset + left;
                    Capture(offset, left, doc.Range(origin + offset, mid));
                    Capture(offset + left, count - left, doc.Range(mid, origin + offset + count));
                    return;
                }
                runs.Add(run);
            }
        }

        private static bool MatchesRuns(Document doc, int origin, List<NativeRun> runs)
        {
            if (runs == null) return true;
            foreach (NativeRun run in runs)
            {
                int start = origin + run.Start;
                Font font = doc.Range(start, start + run.Length).Font;
                if (font.Subscript != run.Sub || font.Superscript != run.Super || font.Italic != run.Italic)
                    return false;
            }
            return true;
        }

        private static void RestoreRuns(Document doc, int origin, List<NativeRun> runs)
        {
            if (runs == null) return;
            foreach (NativeRun run in runs)
            {
                int start = origin + run.Start;
                Font font = doc.Range(start, start + run.Length).Font;
                if (run.Sub != 0) font.Subscript = 1;
                else if (run.Super != 0) font.Superscript = 1;
                else
                {
                    font.Subscript = 0;
                    font.Superscript = 0;
                }
                font.Italic = run.Italic;
            }
        }

        // Word can flatten a mixed run when assigning Range.Text. Short scientific
        // names are cheaper to edit character by character than to inspect via COM.
        // For longer spans split only where the original appearance is mixed.
        internal static List<Tuple<int, int>> PlanEqualLengthChanges(
            string from, string to, Func<int, int, bool> mixed)
        {
            if (from.Length != to.Length) throw new ArgumentException("替换前后的字符数不同。");
            var parts = new List<Tuple<int, int>>();
            void Add(int first, int length)
            {
                if (parts.Count >= 32) throw new InvalidOperationException("目标改动过于分散。");
                if (length > 1 && (length <= 4 || mixed(first, length)))
                {
                    int left = length / 2;
                    Add(first, left);
                    Add(first + left, length - left);
                    return;
                }
                parts.Add(Tuple.Create(first, length));
            }
            for (int i = 0; i < from.Length;)
            {
                if (from[i] == to[i]) { i++; continue; }
                int first = i++;
                while (i < from.Length && from[i] != to[i]) i++;
                Add(first, i - first);
            }
            return parts;
        }

        private static bool MixedAppearance(Range range)
        {
            const int mixed = (int)WdConstants.wdUndefined;
            Font font = range.Font;
            return font.Italic == mixed || font.Bold == mixed || font.Subscript == mixed ||
                font.Superscript == mixed || (int)font.Underline == mixed || font.Size == mixed ||
                (int)font.Color == mixed || (int)range.HighlightColorIndex == mixed ||
                string.IsNullOrEmpty(font.Name);
        }

        // Plan every changed span before the first write. A failed probe or an
        // exhausted edit budget must leave the manuscript untouched.
        private static void ReplaceDifference(Document doc, int start, string from, string to,
            bool protectMixed = true)
        {
            if (from == to) return;
            if (from.Length == to.Length)
            {
                var parts = PlanEqualLengthChanges(from, to, (offset, length) =>
                    MixedAppearance(doc.Range(start + offset, start + offset + length)));
                int written = 0;
                try
                {
                    foreach (var part in parts)
                    {
                        int pos = start + part.Item1;
                        doc.Range(pos, pos + part.Item2).Text = to.Substring(part.Item1, part.Item2);
                        written++;
                    }
                }
                catch
                {
                    while (written > 0)
                    {
                        var part = parts[--written];
                        int pos = start + part.Item1;
                        var r = doc.Range(pos, pos + part.Item2);
                        if (r.Text == to.Substring(part.Item1, part.Item2))
                            r.Text = from.Substring(part.Item1, part.Item2);
                    }
                    throw;
                }
                return;
            }
            int prefix = 0, tail = 0, limit = Math.Min(from.Length, to.Length);
            while (prefix < limit && from[prefix] == to[prefix]) prefix++;
            while (prefix + tail < limit && from[from.Length - tail - 1] == to[to.Length - tail - 1]) tail++;
            var changed = doc.Range(start + prefix, start + from.Length - tail);
            // A length-changing text suggestion has no unambiguous mapping
            // between dissimilar character runs. Never guess which style to keep.
            if (protectMixed && from.Length - prefix - tail > 1 && MixedAppearance(changed))
                throw new InvalidOperationException("拟替换文字包含不同的字符格式，请手工确认。");
            changed.Text = to.Substring(prefix, to.Length - prefix - tail);
        }

        public bool ExecuteCorrection(
            Document doc,
            string issueId,
            string moduleType,
            string newText,
            Action<Range> customFormatAction = null,
            bool protectionAlreadyValidated = false)
        {
            if (doc == null || string.IsNullOrEmpty(issueId) || !IsEditableToken(newText)) return false;
            try
            {
                var history = History(doc);
                var backups = history.Saved;
                if (backups.ContainsKey(issueId)) return false;
                var pending = history.Pending;
                if (!pending.TryGetValue(issueId, out var expected) ||
                    expected.Name != CreateBookmarkName(issueId, moduleType)) return false;
                string name = expected.Name;
                var bookmarks = doc.Bookmarks;
                if (!bookmarks.Exists(name)) return false;
                Range range = bookmarks[name].Range;
                int start = expected.Start;
                string original = expected.Text;
                if ((original == newText && customFormatAction == null) ||
                    !WordWriteGuard.TryValidateTarget(doc, range, start, original, out _)) return false;
                var backup = new IssueBackup
                {
                    IssueId = issueId, BookmarkName = name, OriginalText = original, AppliedText = newText, ExpectedStart = start,
                    OriginalRuns = customFormatAction == null ? null : CaptureRuns(doc, start, range, original.Length)
                };
                if (!ShadingManager.TryReadUniformFill(range, out var fill)) return false;
                bool replaced = false;
                try
                {
                    ReplaceDifference(doc, start, original, newText, customFormatAction == null);
                    replaced = true;
                    Range result = doc.Range(start, start + newText.Length);
                    if (result.Text != newText) throw new InvalidOperationException("改写后的位置不匹配。");
                    if (customFormatAction != null)
                    {
                        customFormatAction(result);
                        if (result.Text != newText) throw new InvalidOperationException("格式化后文本已变化。");
                        backup.AppliedRuns = CaptureRuns(doc, start, result, newText.Length);
                    }
                    doc.Bookmarks.Add(name, result);
                    if (fill == WdColor.wdColorAutomatic)
                    {
                        ShadingManager.ApplyFadedShading(result, moduleType, true);
                        backup.Marked = true;
                    }
                    backups.Add(issueId, backup);
                    pending.Remove(issueId);
                    history.MoveFollowing(start, original.Length, newText.Length);
                    return true;
                }
                catch
                {
                    if (replaced) TryRestore(doc, start, name, newText, original, backup.OriginalRuns, fill);
                    return false;
                }
            }
            catch { return false; }
        }

        private static void TryRestore(Document doc, int start, string name, string attempted, string prior,
            List<NativeRun> priorRuns, WdColor priorFill)
        {
            try
            {
                // Roll back only a validated span. A deleted or collapsed bookmark
                // must never authorize overwriting the following text.
                if (doc.Range(start, start + attempted.Length).Text == attempted)
                    ReplaceDifference(doc, start, attempted, prior, false);
                Range restored = doc.Range(start, start + prior.Length);
                if (restored.Text != prior) return;
                doc.Bookmarks.Add(name, restored);
                RestoreRuns(doc, start, priorRuns);
                if ((int)priorFill != (int)WdConstants.wdUndefined)
                    restored.Shading.BackgroundPatternColor = priorFill;
            }
            catch (Exception error)
            {
                System.Diagnostics.Debug.WriteLine("Correction rollback: " + error.Message);
            }
        }

        public bool ExecuteUndo(
            Document doc,
            string issueId,
            string moduleType,
            bool protectionAlreadyValidated = false)
        {
            try
            {
                if (doc == null || !histories.TryGetValue(doc, out var history)) return false;
                var backups = history.Saved;
                if (!backups.TryGetValue(issueId, out IssueBackup backup) ||
                    backup.BookmarkName != CreateBookmarkName(issueId, moduleType) ||
                    !doc.Bookmarks.Exists(backup.BookmarkName)) return false;
                Range range = doc.Bookmarks[backup.BookmarkName].Range;
                int start = backup.ExpectedStart;
                if (!WordWriteGuard.TryValidateTarget(doc, range, start, backup.AppliedText, out _) ||
                    !MatchesRuns(doc, start, backup.AppliedRuns)) return false;

                if (!ShadingManager.TryReadUniformFill(range, out var fill)) return false;
                bool replaced = false;
                try
                {
                    ReplaceDifference(doc, start, backup.AppliedText, backup.OriginalText, backup.OriginalRuns == null);
                    replaced = true;
                    Range restored = doc.Range(start, start + backup.OriginalText.Length);
                    if (restored.Text != backup.OriginalText) throw new InvalidOperationException("撤销后的位置不匹配。");
                    RestoreRuns(doc, start, backup.OriginalRuns);
                    doc.Bookmarks.Add(backup.BookmarkName, restored);
                    if (backup.Marked && SettingsManager.Current.Colors.TryGetValue(moduleType, out string color) &&
                        fill == SettingsManager.GetFadedColor(color))
                        ShadingManager.ApplyActiveShading(restored, moduleType, true);
                    history.Pending[issueId] = new PendingTarget { Start = start, Text = backup.OriginalText, Name = backup.BookmarkName };
                    backups.Remove(issueId);
                    history.MoveFollowing(start, backup.AppliedText.Length, backup.OriginalText.Length);
                    return true;
                }
                catch
                {
                    if (replaced) TryRestore(doc, start, backup.BookmarkName, backup.OriginalText,
                        backup.AppliedText, backup.AppliedRuns, fill);
                    return false;
                }
            }
            catch { return false; }
        }

        // Checks if an issue has a backup (can be undone)
        public bool CanUndo(Document doc, string issueId)
        {
            return doc != null && histories.TryGetValue(doc, out var history) && history.Saved.ContainsKey(issueId);
        }
    }
}

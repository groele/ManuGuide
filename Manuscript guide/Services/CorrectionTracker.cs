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
        internal List<NativeRun> OriginalRuns { get; set; }
        internal List<NativeRun> AppliedRuns { get; set; }
        internal bool Marked { get; set; }

        // Font attributes preservation
        public int IsSubscript { get; set; } // 0 = false, 1 = true, 9999999 = mixed
        public int IsSuperscript { get; set; }
        public int IsItalic { get; set; }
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
        private sealed class CorrectionHistory
        {
            internal readonly Dictionary<string, IssueBackup> Saved =
                new Dictionary<string, IssueBackup>(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<string, string> Pending =
                new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        private ConditionalWeakTable<object, CorrectionHistory> histories = new ConditionalWeakTable<object, CorrectionHistory>();

        private CorrectionHistory History(Document doc) => histories.GetValue(doc, key => new CorrectionHistory());

        private static readonly object _lock = new object();
        private static CorrectionTracker _instance = null;

        public static CorrectionTracker Instance
        {
            get
            {
                lock (_lock)
                {
                    if (_instance == null)
                    {
                        _instance = new CorrectionTracker();
                    }
                    return _instance;
                }
            }
        }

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
            if (!allowProtected && ProtectedRangeService.IsRangeProtected(range))
            {
                return null;
            }

            string bookmarkName = CreateBookmarkName(issueId, moduleType);
            try
            {
                if (moduleType != "keyword" && moduleType != "protected")
                {
                    var history = History(doc);
                    if (history.Saved.ContainsKey(issueId)) return null;
                    var pending = history.Pending;
                    string text = range.Text;
                    if (!IsEditableToken(text) || range.End - range.Start != text.Length) return null;
                    if (pending.TryGetValue(issueId, out string original) && original != text) return null;
                    if (pending.Count >= DocumentScanContext.MaxIssuesPerScan && !pending.ContainsKey(issueId)) return null;
                    pending[issueId] = text;
                }
                doc.Bookmarks.Add(bookmarkName, range);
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

        // Preserve the existing Word runs around inserted spaces, minus signs
        // and Unicode scripts. Equal-length edits can have disjoint changed spans.
        private static void ReplaceDifference(Document doc, int start, string from, string to)
        {
            if (from == to) return;
            if (from.Length == to.Length)
            {
                var parts = new List<Tuple<int, int>>();
                for (int i = 0; i < from.Length;)
                {
                    if (from[i] == to[i]) { i++; continue; }
                    int first = i++;
                    while (i < from.Length && from[i] != to[i]) i++;
                    parts.Add(Tuple.Create(first, i - first));
                    if (parts.Count > 32) throw new InvalidOperationException("目标改动过于分散。");
                }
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
            doc.Range(start + prefix, start + from.Length - tail).Text = to.Substring(prefix, to.Length - prefix - tail);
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
                string name = FindBookmarkName(doc, issueId, moduleType);
                if (!doc.Bookmarks.Exists(name)) return false;
                Range range = doc.Bookmarks[name].Range;
                int start = range.Start;
                string original = range.Text;
                if (!IsEditableToken(original) || range.End - start != original.Length ||
                    (original == newText && customFormatAction == null) ||
                    (!protectionAlreadyValidated && ProtectedRangeService.IsRangeProtected(range))) return false;

                var pending = history.Pending;
                if (pending.TryGetValue(issueId, out string expected) && expected != original)
                    return false;
                var backup = new IssueBackup
                {
                    IssueId = issueId, BookmarkName = name, OriginalText = original, AppliedText = newText,
                    OriginalRuns = customFormatAction == null ? null : CaptureRuns(doc, start, range, original.Length)
                };
                WdColor fill = range.Shading.BackgroundPatternColor;
                bool replaced = false;
                try
                {
                    ReplaceDifference(doc, start, original, newText);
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
                        ShadingManager.ApplyFadedShading(result, moduleType, protectionAlreadyValidated);
                        backup.Marked = true;
                    }
                    backups.Add(issueId, backup);
                    pending.Remove(issueId);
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
                    ReplaceDifference(doc, start, attempted, prior);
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
                    !doc.Bookmarks.Exists(backup.BookmarkName)) return false;
                Range range = doc.Bookmarks[backup.BookmarkName].Range;
                int start = range.Start;
                if (range.End - start != backup.AppliedText.Length || range.Text != backup.AppliedText ||
                    (!protectionAlreadyValidated && ProtectedRangeService.IsRangeProtected(range)) ||
                    !MatchesRuns(doc, start, backup.AppliedRuns)) return false;

                WdColor fill = range.Shading.BackgroundPatternColor;
                bool replaced = false;
                try
                {
                    ReplaceDifference(doc, start, backup.AppliedText, backup.OriginalText);
                    replaced = true;
                    Range restored = doc.Range(start, start + backup.OriginalText.Length);
                    if (restored.Text != backup.OriginalText) throw new InvalidOperationException("撤销后的位置不匹配。");
                    RestoreRuns(doc, start, backup.OriginalRuns);
                    doc.Bookmarks.Add(backup.BookmarkName, restored);
                    if (backup.Marked && SettingsManager.Current.Colors.TryGetValue(moduleType, out string color) &&
                        fill == SettingsManager.GetFadedColor(color))
                        ShadingManager.ApplyActiveShading(restored, moduleType, protectionAlreadyValidated);
                    history.Pending[issueId] = backup.OriginalText;
                    backups.Remove(issueId);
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

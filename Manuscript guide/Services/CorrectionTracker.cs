using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public partial class CorrectionTracker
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
                        restored.Shading.BackgroundPatternColor = WdColor.wdColorAutomatic;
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

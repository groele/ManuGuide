using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public class IssueBackup
    {
        public string IssueId { get; set; }
        public string BookmarkName { get; set; }
        public string OriginalText { get; set; }
        
        // Font attributes preservation
        public int IsSubscript { get; set; } // 0 = false, 1 = true, 9999999 = mixed
        public int IsSuperscript { get; set; }
        public int IsItalic { get; set; }
    }

    public class CorrectionTracker
    {
        private readonly Dictionary<string, Dictionary<string, IssueBackup>> backupsByDocument =
            new Dictionary<string, Dictionary<string, IssueBackup>>(StringComparer.OrdinalIgnoreCase);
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

            backupsByDocument.Remove(DocumentStateManager.GetDocumentIdentity(doc));
        }

        public void ClearAll()
        {
            backupsByDocument.Clear();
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
                if (doc.Bookmarks.Exists(bookmarkName))
                {
                    doc.Bookmarks[bookmarkName].Delete();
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

        // Executes correction and creates a backup
        public bool ExecuteCorrection(
            Document doc,
            string issueId,
            string moduleType,
            string newText,
            Action<Range> customFormatAction = null,
            bool protectionAlreadyValidated = false)
        {
            string bookmarkName = FindBookmarkName(doc, issueId, moduleType);
            if (!doc.Bookmarks.Exists(bookmarkName)) return false;

            IssueBackup backup = null;
            int originalStart = -1;

            try
            {
                Range range = doc.Bookmarks[bookmarkName].Range;
                if (!protectionAlreadyValidated && ProtectedRangeService.IsRangeProtected(range))
                {
                    return false;
                }

                string originalText = range.Text;
                originalStart = range.Start;

                backup = new IssueBackup
                {
                    IssueId = issueId,
                    BookmarkName = bookmarkName,
                    OriginalText = originalText,
                    IsSubscript = range.Font.Subscript,
                    IsSuperscript = range.Font.Superscript,
                    IsItalic = range.Font.Italic
                };
                GetBackups(doc, true)[issueId] = backup;

                // Formatting-only corrections (notably native subscripts) must
                // not rewrite identical text: Word may delete the bookmark even
                // when the replacement has exactly the same characters.
                if (!string.Equals(originalText, newText, StringComparison.Ordinal))
                {
                    range.Text = newText;
                }

                // Word Bookmarks.Add redefines a named bookmark. Only anchor
                // the final range, after a formatter has made any text changes.
                Range finalRange = doc.Range(originalStart, originalStart + newText.Length);
                customFormatAction?.Invoke(finalRange);
                doc.Bookmarks.Add(bookmarkName, finalRange);

                // Keep a lightweight visible review trace without entering Word comment mode.
                ShadingManager.ApplyFadedShading(finalRange, moduleType, protectionAlreadyValidated);
                return true;
            }
            catch (Exception)
            {
                // Word edits are not inherently transactional. If formatting or
                // shading fails after the text write, restore the original text,
                // aggregate formatting and bookmark before reporting failure.
                TryRollbackFailedCorrection(doc, issueId, bookmarkName, newText, backup, originalStart);
                return false;
            }
        }

        private void TryRollbackFailedCorrection(
            Document doc,
            string issueId,
            string bookmarkName,
            string attemptedText,
            IssueBackup backup,
            int originalStart)
        {
            if (doc == null || backup == null || originalStart < 0)
            {
                return;
            }

            try
            {
                Range changedRange;
                if (doc.Bookmarks.Exists(bookmarkName))
                {
                    changedRange = doc.Bookmarks[bookmarkName].Range;
                }
                else
                {
                    int attemptedLength = (attemptedText ?? string.Empty).Length;
                    int end = Math.Min(doc.Content.End, originalStart + attemptedLength);
                    changedRange = doc.Range(originalStart, Math.Max(originalStart, end));
                }

                // A failed shading write must not prevent rollback of the text.
                try { ShadingManager.ClearPluginRangeTrace(changedRange); }
                catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex.Message); }
                changedRange.Text = backup.OriginalText;
                Range restored = doc.Range(originalStart, originalStart + backup.OriginalText.Length);
                restored.Font.Subscript = backup.IsSubscript;
                restored.Font.Superscript = backup.IsSuperscript;
                restored.Font.Italic = backup.IsItalic;

                if (doc.Bookmarks.Exists(bookmarkName))
                {
                    doc.Bookmarks[bookmarkName].Delete();
                }
                doc.Bookmarks.Add(bookmarkName, restored);

                Dictionary<string, IssueBackup> backups = GetBackups(doc, false);
                backups?.Remove(issueId);
            }
            catch
            {
                // The caller still receives false. A document-level backup and
                // Word's undo record remain the final recovery boundary.
            }
        }

        // Reverts a previous correction
        public bool ExecuteUndo(
            Document doc,
            string issueId,
            string moduleType,
            bool protectionAlreadyValidated = false)
        {
            Dictionary<string, IssueBackup> backups = GetBackups(doc, false);
            if (backups == null || !backups.ContainsKey(issueId)) return false;
            var backup = backups[issueId];

            if (!doc.Bookmarks.Exists(backup.BookmarkName)) return false;

            try
            {
                Range currentRange = doc.Bookmarks[backup.BookmarkName].Range;
                if (!protectionAlreadyValidated && ProtectedRangeService.IsRangeProtected(currentRange))
                {
                    return false;
                }
                
                // Revert text
                currentRange.Text = backup.OriginalText;

                // Re-establish range and bookmark on original text
                Range revertedRange = doc.Range(currentRange.Start, currentRange.Start + backup.OriginalText.Length);
                doc.Bookmarks.Add(backup.BookmarkName, revertedRange);

                // Restore font properties
                revertedRange.Font.Subscript = backup.IsSubscript;
                revertedRange.Font.Superscript = backup.IsSuperscript;
                revertedRange.Font.Italic = backup.IsItalic;

                // Restore high-contrast active diagnostic highlight color
                ShadingManager.ApplyActiveShading(
                    revertedRange,
                    moduleType,
                    protectionAlreadyValidated);

                // Clean up backup entry
                backups.Remove(issueId);
                return true;
            }
            catch
            {
                return false;
            }
        }

        // Checks if an issue has a backup (can be undone)
        public bool CanUndo(Document doc, string issueId)
        {
            Dictionary<string, IssueBackup> backups = GetBackups(doc, false);
            return backups != null && backups.ContainsKey(issueId);
        }

        private Dictionary<string, IssueBackup> GetBackups(Document doc, bool create)
        {
            if (doc == null)
            {
                return null;
            }

            string key = DocumentStateManager.GetDocumentIdentity(doc);
            if (!backupsByDocument.TryGetValue(key, out Dictionary<string, IssueBackup> backups) && create)
            {
                backups = new Dictionary<string, IssueBackup>(StringComparer.OrdinalIgnoreCase);
                backupsByDocument[key] = backups;
            }

            return backups;
        }
    }
}

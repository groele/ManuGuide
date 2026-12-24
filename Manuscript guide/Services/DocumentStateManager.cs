using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    /// <summary>
    /// Bounded, per-document cache for immutable snapshots and scan results.
    /// Reuse is intentionally conservative: only a saved document whose backing
    /// file timestamp is unchanged can reuse formatting-sensitive data.
    /// </summary>
    public static class DocumentStateManager
    {
        private const int MaxCachedDocuments = 4;
        private static readonly object Sync = new object();
        private static readonly Dictionary<string, DocumentState> States =
            new Dictionary<string, DocumentState>(StringComparer.OrdinalIgnoreCase);

        public static bool TryGetReusableSnapshot(
            Document doc,
            SnapshotFeatures requiredFeatures,
            string settingsHash,
            out DocumentSnapshot snapshot, string module = null, bool allowStructureOnly = false)
        {
            snapshot = null;
            if (!CanReuseSavedDocument(doc, out DateTime fileStampUtc))
            {
                return false;
            }

            string key = GetDocumentIdentity(doc);
            lock (Sync)
            {
                if (!States.TryGetValue(key, out DocumentState state) ||
                    state.Snapshot == null ||
                    !state.Snapshot.IsComplete ||
                    !string.Equals(state.SettingsHash, settingsHash, StringComparison.Ordinal) ||
                    state.FileStampUtc != fileStampUtc)
                {
                    return false;
                }

                var stored = state.Snapshot;
                var structure = requiredFeatures & ~DocumentSnapshotBuilder.FontFeatures;
                if ((stored.Features & structure) != structure) return false;
                bool scopeMatches = stored.FormattingScope == null || stored.FormattingScope == "all" ||
                    stored.FormattingScope == module || structure == requiredFeatures;
                if (!scopeMatches || (stored.Features & requiredFeatures) != requiredFeatures)
                {
                    if (!allowStructureOnly) return false;
                    // A subscript pass may have read only the italic suffix of Vth.
                    // Reuse field coordinates, never those partial font indexes.
                    snapshot = stored.WithoutFormatting();
                }
                else snapshot = stored;
                state.LastAccessUtc = DateTime.UtcNow;
            }
            // A field refresh can change same-length visible results without a disk write.
            // Never read Word objects while holding the shared cache lock.
            if (IsSnapshotCurrent(doc, snapshot, out _)) return true;
            snapshot = null;
            InvalidateDocument(doc);
            return false;
        }

        public static void StoreSnapshot(Document doc, DocumentSnapshot snapshot, string settingsHash)
        {
            if (doc == null || snapshot == null || !snapshot.IsComplete || !snapshot.WasDocumentSaved ||
                snapshot.SourceFileWriteTimeUtc == DateTime.MinValue ||
                !CanReuseSavedDocument(doc, out DateTime fileStampUtc) ||
                snapshot.SourceFileWriteTimeUtc != fileStampUtc)
            {
                return;
            }

            string key = GetDocumentIdentity(doc);
            lock (Sync)
            {
                if (!States.TryGetValue(key, out DocumentState state))
                {
                    state = new DocumentState();
                    States[key] = state;
                }

                state.Snapshot = snapshot;
                state.SettingsHash = settingsHash;
                state.FileStampUtc = fileStampUtc;
                state.LastAccessUtc = DateTime.UtcNow;
                state.Results.Clear();
                TrimCache();
            }
        }

        public static bool TryGetCachedIssues(
            Document doc,
            string moduleType,
            DocumentSnapshot snapshot,
            string settingsHash,
            out List<IssueItem> issues)
        {
            issues = null;
            if (doc == null || snapshot == null)
            {
                return false;
            }

            string key = GetDocumentIdentity(doc);
            string resultKey = BuildResultKey(moduleType, snapshot.SnapshotId, settingsHash);
            lock (Sync)
            {
                if (States.TryGetValue(key, out DocumentState state) &&
                    state.Results.TryGetValue(resultKey, out List<IssueItem> cached))
                {
                    state.LastAccessUtc = DateTime.UtcNow;
                    issues = CloneIssues(cached);
                    return true;
                }

                // Only complete, untruncated scans reach StoreIssues. A module
                // view of "all" therefore needs no additional regex or Word pass.
                if (state != null && moduleType != "all" && state.Results.TryGetValue(
                    BuildResultKey("all", snapshot.SnapshotId, settingsHash), out var full))
                {
                    state.LastAccessUtc = DateTime.UtcNow;
                    issues = CloneIssues(full.Where(i => i.Type == moduleType));
                    return true;
                }
            }

            return false;
        }

        public static void StoreIssues(
            Document doc,
            string moduleType,
            DocumentSnapshot snapshot,
            string settingsHash,
            List<IssueItem> issues)
        {
            if (doc == null || snapshot == null || issues == null)
            {
                return;
            }

            string key = GetDocumentIdentity(doc);
            string resultKey = BuildResultKey(moduleType, snapshot.SnapshotId, settingsHash);
            lock (Sync)
            {
                if (!States.TryGetValue(key, out DocumentState state) ||
                    !ReferenceEquals(state.Snapshot, snapshot))
                {
                    return;
                }

                state.Results[resultKey] = CloneIssues(issues);
                state.LastAccessUtc = DateTime.UtcNow;
            }
        }

        public static void InvalidateDocument(Document doc)
        {
            if (doc == null)
            {
                return;
            }

            string key = GetDocumentIdentity(doc);
            string path = GetDocumentPath(doc);
            lock (Sync)
            {
                States.Remove(key);
                if (!string.IsNullOrEmpty(path))
                {
                    string prefix = path + "|";
                    foreach (string relatedKey in States.Keys
                        .Where(value => value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                        .ToList())
                    {
                        States.Remove(relatedKey);
                    }
                }
            }
        }

        public static void InvalidateAll()
        {
            lock (Sync)
            {
                States.Clear();
            }
        }

        public static bool IsSnapshotCurrent(Document doc, DocumentSnapshot snapshot, out string reason)
        {
            reason = null;
            if (doc == null || snapshot == null)
            {
                reason = "文档或快照不存在";
                return false;
            }

            try
            {
                var content = doc.Content;
                string currentText = content.Text ?? string.Empty;
                if (content.End != snapshot.ContentEnd ||
                    !string.Equals(currentText, snapshot.SourceText ?? snapshot.FullText, StringComparison.Ordinal))
                {
                    reason = "扫描后正文内容已经变化";
                    return false;
                }

                if (snapshot.WasDocumentSaved && !doc.Saved)
                {
                    reason = "扫描后文档出现了尚未保存的文本或格式更改";
                    return false;
                }

                if (snapshot.WasDocumentSaved && doc.Saved &&
                    snapshot.SourceFileWriteTimeUtc != DateTime.MinValue &&
                    File.Exists(doc.FullName) &&
                    File.GetLastWriteTimeUtc(doc.FullName) != snapshot.SourceFileWriteTimeUtc)
                {
                    reason = "扫描后磁盘文档版本已经变化";
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                reason = "无法验证文档版本：" + ex.Message;
                return false;
            }
        }

        public static string ComputeSettingsHash(PluginSettings settings)
        {
            settings = settings ?? new PluginSettings();
            var sb = new StringBuilder();
            sb.Append("UseNativeSubscript=").Append(settings.UseNativeSubscript).Append(';');
            sb.Append("EnableElementSubscriptConversion=").Append(settings.EnableElementSubscriptConversion).Append(';');
            sb.Append("UnifyGreekMu=").Append(settings.UnifyGreekMu).Append(';');
            sb.Append("EquationPunctuation=").Append(settings.EquationPunctuation).Append(';');
            sb.Append("CrossRefCapitalization=").Append(settings.CrossRefCapitalization).Append(';');
            sb.Append("VariableLock=").Append(settings.VariableLock).Append(';');
            sb.Append("DetectExistingItalics=").Append(settings.DetectExistingItalics).Append(';');
            sb.Append("CasingThreshold=").Append(settings.CasingRatioThreshold).Append(';');
            sb.Append("MaxAcronymLag=").Append(settings.MaxAcronymLagCharacters).Append(';');
            sb.Append("WhitelistCasing=").Append(settings.WhitelistCasing ?? string.Empty).Append(';');
            sb.Append("WhitelistAcronyms=").Append(settings.WhitelistAcronyms ?? string.Empty).Append(';');

            if (settings.EnabledRules != null)
            {
                foreach (KeyValuePair<string, bool> entry in settings.EnabledRules.OrderBy(
                    value => value.Key,
                    StringComparer.Ordinal))
                {
                    sb.Append(entry.Key).Append('=').Append(entry.Value).Append(';');
                }
            }

            using (SHA256 sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(sb.ToString()));
                return Convert.ToBase64String(hash);
            }
        }

        private static bool CanReuseSavedDocument(Document doc, out DateTime fileStampUtc)
        {
            fileStampUtc = DateTime.MinValue;
            if (doc == null)
            {
                return false;
            }

            try
            {
                if (!doc.Saved || string.IsNullOrEmpty(doc.FullName) || !File.Exists(doc.FullName))
                {
                    return false;
                }

                fileStampUtc = File.GetLastWriteTimeUtc(doc.FullName);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static string GetDocumentIdentity(Document doc)
        {
            return GetDocumentPath(doc) + "|" + RuntimeHelpers.GetHashCode(doc);
        }

        private static string GetDocumentPath(Document doc)
        {
            try
            {
                return doc == null ? string.Empty : (doc.FullName ?? string.Empty);
            }
            catch
            {
                return string.Empty;
            }
        }

        private static string BuildResultKey(string moduleType, string snapshotId, string settingsHash)
        {
            return (moduleType ?? string.Empty) + "|" +
                   (snapshotId ?? string.Empty) + "|" +
                   (settingsHash ?? string.Empty);
        }

        private static List<IssueItem> CloneIssues(IEnumerable<IssueItem> source)
        {
            var clone = new List<IssueItem>();
            foreach (IssueItem issue in source)
            {
                if (issue == null)
                {
                    continue;
                }

                clone.Add(new IssueItem
                {
                    IssueId = Guid.NewGuid().ToString(),
                    Type = issue.Type,
                    Subtype = issue.Subtype,
                    RuleId = issue.RuleId,
                    RuleTitle = issue.RuleTitle,
                    MatchReason = issue.MatchReason,
                    Start = issue.Start,
                    End = issue.End,
                    OriginalText = issue.OriginalText,
                    RecommendFix = issue.RecommendFix,
                    Desc = issue.Desc,
                    Context = issue.Context,
                    TargetMark = issue.TargetMark,
                    CanAutoFix = issue.CanAutoFix,
                    AutoFixReason = issue.AutoFixReason
                });
            }
            return clone;
        }

        private static void TrimCache()
        {
            while (States.Count > MaxCachedDocuments)
            {
                KeyValuePair<string, DocumentState> oldest = States.OrderBy(
                    entry => entry.Value.LastAccessUtc).First();
                States.Remove(oldest.Key);
            }
        }

        private sealed class DocumentState
        {
            public DocumentSnapshot Snapshot { get; set; }
            public string SettingsHash { get; set; }
            public DateTime FileStampUtc { get; set; }
            public DateTime LastAccessUtc { get; set; }
            public Dictionary<string, List<IssueItem>> Results { get; } =
                new Dictionary<string, List<IssueItem>>(StringComparer.OrdinalIgnoreCase);
        }
    }
}

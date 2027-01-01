using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    /// <summary>
    /// Bounded, per-document cache for immutable snapshots and scan results.
    /// Reuse is intentionally conservative: only a saved document whose backing
    /// file timestamp is unchanged can reuse formatting-sensitive data.
    /// </summary>
    public static partial class DocumentStateManager
    {
        private const int MaxCachedDocuments = 4;

        private static readonly object Sync = new object();

        private static readonly Dictionary<string, DocumentState> States =
            new Dictionary<string, DocumentState>(StringComparer.OrdinalIgnoreCase);

        // Detect an accidental handoff to a different open document even when
        // its text and file timestamp match. Neither table keeps Word alive.
        private static readonly ConditionalWeakTable<DocumentSnapshot, WeakReference<object>> Owners =
            new ConditionalWeakTable<DocumentSnapshot, WeakReference<object>>();

        private static ConditionalWeakTable<object, object> epochs = new ConditionalWeakTable<object, object>();

        internal static void BindOwner(DocumentSnapshot snapshot, Document doc)
        {
            Owners.Add(snapshot, new WeakReference<object>(doc));
        }

        internal static object GetScanEpoch(Document doc)
        {
            lock (Sync) return epochs.GetValue(doc, _ => new object());
        }

        internal static bool BelongsTo(DocumentSnapshot snapshot, Document doc)
        {
            return !Owners.TryGetValue(snapshot, out var owner) ||
                (owner.TryGetTarget(out var original) && ReferenceEquals(original, doc));
        }

        public static bool TryGetReusableSnapshot(
            Document doc,
            SnapshotFeatures requiredFeatures,
            string settingsHash,
            out DocumentSnapshot snapshot, string module = null, bool allowStructureOnly = false)
        {
            snapshot = null;
            // A definite miss does not need a Word Saved/FullName round trip
            // or filesystem metadata. This check can only deny reuse. Every
            // possible hit still passes the owner, version and text checks.
            if (doc == null || !HasCachedView(doc, settingsHash)) return false;
            if (!CanReuseSavedDocument(doc, out DateTime fileStampUtc, out string path))
                return false;

            string key = BuildIdentity(doc, path);
            DocumentState state;
            lock (Sync)
            {
                if (!States.TryGetValue(key, out state) ||
                    !string.Equals(state.SettingsHash, settingsHash, StringComparison.Ordinal) ||
                    state.FileStampUtc != fileStampUtc)
                    return false;

                var structure = requiredFeatures & ~DocumentSnapshotBuilder.FontFeatures;
                DocumentSnapshot structural = null;
                foreach (var stored in state.Views)
                {
                    if (!stored.IsComplete || !stored.WasDocumentSaved || !BelongsTo(stored, doc) ||
                        (stored.Features & structure) != structure) continue;
                    structural = stored;
                    // "all" covers the current scanners' candidate positions only.
                    // A generic request for a complete font index has no module.
                    bool scopeMatches = stored.FormattingScope == null || structure == requiredFeatures ||
                        (!string.IsNullOrEmpty(module) &&
                         (stored.FormattingScope == "all" || stored.FormattingScope == module));
                    if (!scopeMatches || (stored.Features & requiredFeatures) != requiredFeatures) continue;
                    snapshot = stored;
                    if (state.HasResults(stored, module)) break;
                }
                if (snapshot == null)
                {
                    if (!allowStructureOnly || structural == null) return false;
                    snapshot = structural.WithoutFormatting();
                    BindOwner(snapshot, doc);
                }
                state.LastAccessUtc = DateTime.UtcNow;
            }
            // A field refresh can change same-length results without a disk write.
            // File version and Saved were checked above. Do not repeat them here.
            if (TextMatches(doc, snapshot)) return true;
            lock (Sync)
            {
                if (States.TryGetValue(key, out var existing) && ReferenceEquals(existing, state))
                    States.Remove(key);
            }
            snapshot = null;
            return false;
        }

        private static bool HasCachedView(Document doc, string settingsHash)
        {
            lock (Sync)
            {
                foreach (var state in States.Values)
                {
                    if (state.SettingsHash != settingsHash) continue;
                    foreach (var view in state.Views)
                        if (BelongsTo(view, doc)) return true;
                }
                return false;
            }
        }

        public static void StoreSnapshot(Document doc, DocumentSnapshot snapshot, string settingsHash) =>
            StoreSnapshot(doc, snapshot, settingsHash, null);

        internal static void StoreSnapshot(Document doc, DocumentSnapshot snapshot, string settingsHash, object epoch)
        {
            if (doc == null || snapshot == null || !snapshot.IsComplete || !snapshot.WasDocumentSaved ||
                snapshot.SourceFileWriteTimeUtc == DateTime.MinValue ||
                !BelongsTo(snapshot, doc) ||
                !CanReuseSavedDocument(doc, out DateTime fileStampUtc, out string path) ||
                snapshot.SourceFileWriteTimeUtc != fileStampUtc)
            {
                return;
            }

            string key = BuildIdentity(doc, path);
            lock (Sync)
            {
                if (epoch != null && (!epochs.TryGetValue(doc, out var active) || !ReferenceEquals(epoch, active)))
                    return;
                // Keep other module views only if they share the exact managed
                // structure built by the same read, not merely equal text.
                if (!States.TryGetValue(key, out var state) || state.FileStampUtc != fileStampUtc ||
                    state.SettingsHash != settingsHash || state.Views.Count == 0 ||
                    !ReferenceEquals(state.Views[0].ScannableRanges, snapshot.ScannableRanges))
                {
                    state = new DocumentState { SettingsHash = settingsHash, FileStampUtc = fileStampUtc };
                    States[key] = state;
                }
                state.PutView(snapshot);
                state.LastAccessUtc = DateTime.UtcNow;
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
            List<IssueItem> cached;
            bool filter = false;
            lock (Sync)
            {
                if (!States.TryGetValue(key, out var state) || state.SettingsHash != settingsHash ||
                    !state.Views.Contains(snapshot)) return false;
                if (!state.Results.TryGetValue(BuildResultKey(moduleType, snapshot.SnapshotId), out cached))
                {
                    // Only complete untruncated scans reach StoreIssues.
                    if (DiagnosticModuleRegistry.Find(moduleType) == null ||
                        !state.Results.TryGetValue(BuildResultKey("all", snapshot.SnapshotId), out cached))
                        return false;
                    filter = true;
                }
                state.LastAccessUtc = DateTime.UtcNow;
            }
            // Cache lists are never mutated in place. Clone outside the shared lock.
            issues = CloneIssues(filter ? cached.Where(i =>
                string.Equals(i.Type, moduleType, StringComparison.OrdinalIgnoreCase)) : cached);
            return true;
        }

        public static void StoreIssues(
            Document doc, string moduleType, DocumentSnapshot snapshot, string settingsHash, List<IssueItem> issues)
        {
            if (doc == null || snapshot == null || issues == null || !snapshot.WasDocumentSaved ||
                snapshot.SourceFileWriteTimeUtc == DateTime.MinValue) return;
            string key = GetDocumentIdentity(doc);
            var copy = CloneIssues(issues);
            lock (Sync)
            {
                if (!States.TryGetValue(key, out var state) || state.SettingsHash != settingsHash ||
                    !state.Views.Contains(snapshot)) return;
                state.Results[BuildResultKey(moduleType, snapshot.SnapshotId)] = copy;
                state.LastAccessUtc = DateTime.UtcNow;
            }
        }

        public static void InvalidateDocument(Document doc)
        {
            if (doc == null)
            {
                return;
            }

            string path = GetDocumentPath(doc);
            string key = BuildIdentity(doc, path);
            lock (Sync)
            {
                epochs.Remove(doc);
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
                epochs = new ConditionalWeakTable<object, object>();
                States.Clear();
            }
        }

        private static bool TextMatches(Document doc, DocumentSnapshot snapshot)
        {
            try
            {
                var content = doc.Content;
                return content.End == snapshot.ContentEnd &&
                    string.Equals(content.Text ?? string.Empty, snapshot.SourceText ?? snapshot.FullText, StringComparison.Ordinal);
            }
            catch { return false; }
        }

        public static bool IsSnapshotCurrent(Document doc, DocumentSnapshot snapshot, out string reason)
        {
            reason = null;
            if (doc == null || snapshot == null)
            {
                reason = "文档或快照不存在";
                return false;
            }

            if (!BelongsTo(snapshot, doc))
            {
                reason = "扫描结果属于另一份文档";
                return false;
            }
            if (!TextMatches(doc, snapshot))
            {
                reason = "无法读取正文或扫描后正文内容已经变化";
                return false;
            }
            try
            {
                if (!snapshot.WasDocumentSaved) return true;
                if (!doc.Saved)
                {
                    reason = "扫描后文档出现了尚未保存的文本或格式更改";
                    return false;
                }
                if (snapshot.SourceFileWriteTimeUtc != DateTime.MinValue)
                {
                    string path = doc.FullName;
                    if (!TryGetStamp(path, out var stamp) || stamp != snapshot.SourceFileWriteTimeUtc)
                    {
                        reason = "无法确认本地文件版本或磁盘文档已经变化";
                        return false;
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                reason = "无法验证文档版本：" + ex.Message;
                return false;
            }
        }

        private static string BuildIdentity(Document doc, string path) => path + "|" + RuntimeHelpers.GetHashCode(doc);

        private static string BuildResultKey(string moduleType, string snapshotId) =>
            snapshotId + "|" + moduleType;
    }
}

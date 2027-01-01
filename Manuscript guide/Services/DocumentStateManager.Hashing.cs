using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public static partial class DocumentStateManager
    {
        public static string ComputeSettingsHash(PluginSettings settings)
        {
            settings = settings ?? new PluginSettings();
            var sb = new StringBuilder();
            sb.Append("UseNativeSubscript=").Append(settings.UseNativeSubscript).Append(';');
            sb.Append("CasingThreshold=").Append(settings.CasingRatioThreshold).Append(';');
            sb.Append("MaxAcronymLag=").Append(settings.MaxAcronymLagCharacters).Append(';');
            // Whitelist entries may contain semicolons or field labels.
            AppendString(sb, settings.WhitelistCasing);
            AppendString(sb, settings.WhitelistAcronyms);

            var journal = JournalStandards.ActiveForScan(settings);
            if (journal != null)
            {
                AppendString(sb, journal.Id);
                AppendString(sb, journal.Name);
                foreach (var rule in journal.Rules)
                {
                    AppendString(sb, rule.Id);
                    AppendString(sb, rule.Category);
                    AppendString(sb, rule.Source);
                    AppendString(sb, rule.Replacement);
                    AppendString(sb, rule.Note);
                    sb.Append(rule.Italic.HasValue ? (rule.Italic.Value ? 1 : 0) : -1).Append(rule.Enabled).Append(rule.MatchCase).Append(rule.WholeWord).Append(rule.AllowFix).Append(';');
                }
            }

            if (settings.EnabledRules != null)
            {
                foreach (KeyValuePair<string, bool> entry in settings.EnabledRules.OrderBy(
                    value => value.Key,
                    StringComparer.Ordinal))
                {
                    // Cleanup and backup preferences are checked when invoked.
                    // They cannot affect scanner candidates or cached positions.
                    if (entry.Key == "global.point_before_format" || entry.Key == "global.point_before_restore" ||
                        entry.Key == "global.auto_backup_before_bulk_fix" ||
                        entry.Key == "global.preserve_user_highlights") continue;
                    AppendString(sb, entry.Key);
                    sb.Append(entry.Value).Append(';');
                }
            }

            using (SHA256 sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(sb.ToString()));
                return Convert.ToBase64String(hash);
            }
        }

        private static void AppendString(StringBuilder buffer, string value)
        {
            buffer.Append(value?.Length ?? 0).Append(':').Append(value).Append(';');
        }

        internal static bool TryGetStamp(string path, out DateTime stamp)
        {
            stamp = DateTime.MinValue;
            if (string.IsNullOrWhiteSpace(path) || DocumentBackupService.IsCloudPath(path)) return false;
            try
            {
                if (!Path.IsPathRooted(path)) return false;
                var file = new FileInfo(path);
                if (!file.Exists) return false;
                stamp = file.LastWriteTimeUtc;
                return true;
            }
            catch (Exception ex) when (ex is IOException || ex is NotSupportedException ||
                ex is UnauthorizedAccessException || ex is ArgumentException || ex is System.Security.SecurityException)
            {
                // The live document can still be scanned. A missing timestamp
                // only disables reuse; validation fails if an old stamp existed.
                return false;
            }
        }

        private static bool CanReuseSavedDocument(Document doc, out DateTime fileStampUtc, out string path)
        {
            fileStampUtc = DateTime.MinValue;
            path = null;
            if (doc == null) return false;
            try
            {
                if (!doc.Saved) return false;
                path = doc.FullName;
                return TryGetStamp(path, out fileStampUtc);
            }
            catch { return false; }
        }

        public static string GetDocumentIdentity(Document doc) => BuildIdentity(doc, GetDocumentPath(doc));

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

        private static List<IssueItem> CloneIssues(IEnumerable<IssueItem> source)
        {
            var clone = source is ICollection<IssueItem> collection
                ? new List<IssueItem>(collection.Count) : new List<IssueItem>();
            foreach (IssueItem issue in source)
            {
                if (issue == null)
                {
                    continue;
                }

                clone.Add(new IssueItem
                {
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
                    JournalRuleStamp = issue.JournalRuleStamp,
                    JournalConflict = issue.JournalConflict,
                    JournalItalic = issue.JournalItalic,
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
            // All views share the body, protected spans, paragraphs and equations.
            public List<DocumentSnapshot> Views { get; } = new List<DocumentSnapshot>();

            public bool HasResults(DocumentSnapshot view, string module) =>
                Results.ContainsKey(BuildResultKey(module, view.SnapshotId)) ||
                Results.ContainsKey(BuildResultKey("all", view.SnapshotId));

            public void PutView(DocumentSnapshot view)
            {
                if (Views.Contains(view)) return;
                if (Views.Count >= 4)
                {
                    string prefix = Views[0].SnapshotId + "|";
                    Views.RemoveAt(0);
                    foreach (var key in Results.Keys.Where(k => k.StartsWith(prefix, StringComparison.Ordinal)).ToList())
                        Results.Remove(key);
                }
                Views.Add(view);
            }

            public string SettingsHash { get; set; }
            public DateTime FileStampUtc { get; set; }
            public DateTime LastAccessUtc { get; set; }
            public Dictionary<string, List<IssueItem>> Results { get; } =
                new Dictionary<string, List<IssueItem>>(StringComparer.OrdinalIgnoreCase);
        }
    }
}

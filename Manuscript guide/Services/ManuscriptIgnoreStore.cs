using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    public sealed class ManuscriptIgnoreEntry
    {
        public string RuleId { get; set; }
        public string OriginalText { get; set; }
        public string Subtype { get; set; }
        public string CreatedUtc { get; set; }
    }

    // Stores per-manuscript ignored (RuleId, OriginalText) pairs inside the
    // manuscript's dedicated recovery metadata directory without altering the DOCX
    // or polluting global settings-v4.json.
    internal static class ManuscriptIgnoreStore
    {
        private const int MaxEntries = 500;
        private const string FileName = "ignore-v4.xml";
        private static readonly UTF8Encoding Utf8NoBom = new UTF8Encoding(false);

        internal static bool CanPersistForPath(string documentPath)
        {
            if (string.IsNullOrWhiteSpace(documentPath)) return false;
            return Path.IsPathRooted(documentPath) || DocumentBackupService.IsCloudPath(documentPath);
        }

        private static string GetFolderAndFile(string documentPath, string recoveryDirectory, out string filePath)
        {
            string recovery = recoveryDirectory ?? DocumentBackupService.RecoveryDirectory;
            var identity = BackupIdentity.Resolve(documentPath, recovery);
            string folder = Path.Combine(recovery, "Details", identity.Key);
            filePath = Path.Combine(folder, FileName);
            return folder;
        }

        private static (string RuleId, string OriginalText) KeyOf(string ruleId, string originalText) =>
            ((ruleId ?? string.Empty).Trim().ToUpperInvariant(), originalText ?? string.Empty);

        internal static IReadOnlyList<ManuscriptIgnoreEntry> Load(string documentPath, string recoveryDirectory = null)
        {
            if (!CanPersistForPath(documentPath)) return Array.Empty<ManuscriptIgnoreEntry>();
            try
            {
                GetFolderAndFile(documentPath, recoveryDirectory, out string filePath);
                return ReadEntries(filePath);
            }
            catch
            {
                return Array.Empty<ManuscriptIgnoreEntry>();
            }
        }

        internal static bool Add(string documentPath, IssueItem issue, string recoveryDirectory = null)
        {
            if (!CanPersistForPath(documentPath) || issue == null ||
                string.IsNullOrWhiteSpace(issue.RuleId) || string.IsNullOrEmpty(issue.OriginalText))
                return false;

            string folder = GetFolderAndFile(documentPath, recoveryDirectory, out string filePath);
            Directory.CreateDirectory(folder);
            PackageReader.ValidateLocal(folder);
            using (BackupDetails.Lock(folder))
            {
                var entries = ReadEntries(filePath).ToList();
                var target = KeyOf(issue.RuleId, issue.OriginalText);
                if (entries.Any(e => KeyOf(e.RuleId, e.OriginalText) == target))
                    return false;
                if (entries.Count >= MaxEntries)
                    return false;

                entries.Add(new ManuscriptIgnoreEntry
                {
                    RuleId = issue.RuleId.Trim(),
                    OriginalText = issue.OriginalText,
                    Subtype = issue.Subtype ?? string.Empty,
                    CreatedUtc = DateTime.UtcNow.ToString("O")
                });
                WriteEntries(folder, filePath, entries);
                return true;
            }
        }

        internal static bool Remove(string documentPath, string ruleId, string originalText, string recoveryDirectory = null)
        {
            if (!CanPersistForPath(documentPath) ||
                string.IsNullOrWhiteSpace(ruleId) || string.IsNullOrEmpty(originalText))
                return false;

            string folder = GetFolderAndFile(documentPath, recoveryDirectory, out string filePath);
            if (!Directory.Exists(folder) || !File.Exists(filePath)) return false;
            PackageReader.ValidateLocal(folder);
            using (BackupDetails.Lock(folder))
            {
                var entries = ReadEntries(filePath).ToList();
                var target = KeyOf(ruleId, originalText);
                int removed = entries.RemoveAll(e => KeyOf(e.RuleId, e.OriginalText) == target);
                if (removed == 0) return false;
                if (entries.Count == 0)
                    DeleteIfExists(filePath);
                else
                    WriteEntries(folder, filePath, entries);
                return true;
            }
        }

        internal static int Clear(string documentPath, string recoveryDirectory = null)
        {
            if (!CanPersistForPath(documentPath)) return 0;
            string folder = GetFolderAndFile(documentPath, recoveryDirectory, out string filePath);
            if (!Directory.Exists(folder) || !File.Exists(filePath)) return 0;
            PackageReader.ValidateLocal(folder);
            using (BackupDetails.Lock(folder))
            {
                var entries = ReadEntries(filePath);
                DeleteIfExists(filePath);
                return entries.Count;
            }
        }

        internal static int FilterIgnored(string documentPath, List<IssueItem> issues, string recoveryDirectory = null)
        {
            if (issues == null || issues.Count == 0 || !CanPersistForPath(documentPath)) return 0;
            var entries = Load(documentPath, recoveryDirectory);
            if (entries.Count == 0) return 0;
            var lookup = new HashSet<(string RuleId, string OriginalText)>(
                entries.Select(e => KeyOf(e.RuleId, e.OriginalText)));
            return issues.RemoveAll(item =>
                item != null &&
                !string.IsNullOrWhiteSpace(item.RuleId) &&
                !string.IsNullOrEmpty(item.OriginalText) &&
                lookup.Contains(KeyOf(item.RuleId, item.OriginalText)));
        }

        private static List<ManuscriptIgnoreEntry> ReadEntries(string filePath)
        {
            try { File.GetAttributes(filePath); }
            catch (FileNotFoundException) { return new List<ManuscriptIgnoreEntry>(); }
            catch (DirectoryNotFoundException) { return new List<ManuscriptIgnoreEntry>(); }

            PackageReader.ValidateLocal(filePath);
            using (var input = File.OpenRead(filePath))
            using (var reader = XmlReader.Create(input, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreWhitespace = true,
                MaxCharactersInDocument = 262144
            }))
            {
                var doc = XDocument.Load(reader);
                var root = doc.Root;
                if (root == null || root.Name != "ignores") return new List<ManuscriptIgnoreEntry>();
                var list = new List<ManuscriptIgnoreEntry>();
                foreach (var el in root.Elements("entry"))
                {
                    if (list.Count >= MaxEntries) break;
                    string ruleId = (string)el.Attribute("ruleId");
                    string original = el.Element("text")?.Value;
                    if (string.IsNullOrWhiteSpace(ruleId) || string.IsNullOrEmpty(original)) continue;
                    list.Add(new ManuscriptIgnoreEntry
                    {
                        RuleId = ruleId.Trim(),
                        OriginalText = original,
                        Subtype = (string)el.Attribute("subtype") ?? string.Empty,
                        CreatedUtc = (string)el.Attribute("createdUtc") ?? string.Empty
                    });
                }
                return list;
            }
        }

        private static void WriteEntries(string folder, string filePath, List<ManuscriptIgnoreEntry> entries)
        {
            var root = new XElement("ignores",
                new XAttribute("version", "4"),
                entries.Select(e => new XElement("entry",
                    new XAttribute("ruleId", e.RuleId ?? string.Empty),
                    new XAttribute("subtype", e.Subtype ?? string.Empty),
                    new XAttribute("createdUtc", e.CreatedUtc ?? string.Empty),
                    new XElement("text", e.OriginalText ?? string.Empty))));

            string temp = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                var doc = new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
                using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                using (var writer = XmlWriter.Create(stream, new XmlWriterSettings
                {
                    Encoding = Utf8NoBom,
                    Indent = true,
                    CheckCharacters = true
                }))
                {
                    doc.Save(writer);
                    writer.Flush();
                    stream.Flush(true);
                }

                if (File.Exists(filePath))
                {
                    PackageReader.ValidateLocal(filePath);
                    File.Replace(temp, filePath, null);
                }
                else
                {
                    File.Move(temp, filePath);
                }
            }
            finally
            {
                DeleteIfExists(temp);
            }
        }

        private static void DeleteIfExists(string path)
        {
            try
            {
                if (File.Exists(path)) File.Delete(path);
            }
            catch
            {
            }
        }
    }
}

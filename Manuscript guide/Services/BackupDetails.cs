using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace Manuscript_guide.Services
{
    // One local record per backup. No custom properties are written into the user's DOCX.
    internal sealed class BackupDetails
    {
        internal readonly string Title, Notes, Revision;
        internal readonly bool Pinned;
        internal bool Unavailable => Revision == null;

        private BackupDetails(string revision, string title = "", string notes = "", bool pinned = false)
        {
            Revision = revision;
            Title = title;
            Notes = notes;
            Pinned = pinned;
        }

        private static string Record(string folder, string file) =>
            Path.Combine(folder, TimedBackupPlan.SourceKey(file) + ".xml");

        // Indexed names include the manuscript key, timestamp, nonce and digest.
        // Anchor new records to that name, and continue to edit old path-based
        // records in place. Conflicting records must never release a pin.
        internal static BackupDetails Find(string folder, string file, BackupIdentity identity, out string recordName)
        {
            recordName = identity == null ? file : Path.GetFileName(file);
            var details = Load(folder, recordName);
            if (identity == null) return details;
            string leaf = recordName;
            foreach (var previous in new[] { file }.Concat(identity.PriorFolders.Select(p => Path.Combine(p, leaf)))
                .Distinct(StringComparer.OrdinalIgnoreCase))
            {
                var old = Load(folder, previous);
                if (old.Revision == "") continue;
                if (details.Revision != "") return new BackupDetails(null, pinned: true);
                recordName = previous;
                details = old;
            }
            return details;
        }

        internal static BackupDetails Load(string folder, string file)
        {
            try
            {
                string path = Record(folder, file);
                // File.Exists also returns false on access denied. Only treat a genuinely
                // missing file as unpinned; damaged or unreadable metadata protects the copy.
                try { File.GetAttributes(path); }
                catch (FileNotFoundException) { return new BackupDetails(""); }
                catch (DirectoryNotFoundException) { return new BackupDetails(""); }
                PackageReader.ValidateLocal(path);
                using (var stream = File.OpenRead(path))
                using (var reader = XmlReader.Create(stream, new XmlReaderSettings
                    { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 8192 }))
                {
                    var root = XDocument.Load(reader).Root;
                    string revision = (string)root.Attribute("revision");
                    string title = (string)root.Element("title"), notes = (string)root.Element("notes");
                    if (root.Name != "backup" || !Guid.TryParseExact(revision, "N", out _) ||
                        !bool.TryParse((string)root.Attribute("pinned"), out bool pinned) ||
                        title == null || notes == null || title.Length > 60 || notes.Length > 500 ||
                        (string)root.Attribute("key") != TimedBackupPlan.SourceKey(file))
                        throw new InvalidDataException();
                    return new BackupDetails(revision, title, notes, pinned);
                }
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException ||
                ex is InvalidDataException || ex is XmlException || ex is System.Security.SecurityException)
            {
                return new BackupDetails(null, pinned: true);
            }
        }

        // Serialize pin changes with both kinds of cleanup, including another Word instance.
        // OpenOrCreate recovers automatically from orphaned zero-byte lock files after a crash/BSOD,
        // while FileShare.None still rejects concurrent active writers.
        internal static FileStream Lock(string folder)
        {
            Directory.CreateDirectory(folder);
            PackageReader.ValidateLocal(folder);
            string lockPath = Path.Combine(folder, "write.lock");
            for (int attempt = 0; ; attempt++)
            {
                try
                {
                    if (File.Exists(lockPath))
                    {
                        if ((File.GetAttributes(lockPath) & FileAttributes.ReparsePoint) != 0)
                            throw new IOException("锁文件指向其他位置。");
                    }
                    return new FileStream(lockPath, FileMode.OpenOrCreate,
                        FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose);
                }
                catch (Exception ex) when ((ex is IOException || ex is UnauthorizedAccessException) && attempt < 4)
                {
                    System.Threading.Thread.Sleep(25 * (attempt + 1));
                }
            }
        }

        internal void CheckCurrent(string folder, string file)
        {
            if (Unavailable || Load(folder, file).Revision != Revision)
                throw new InvalidOperationException("版本信息已改变或无法读取，请刷新时间线。");
        }

        internal void Save(BackupEntry entry, string title, string notes, bool pinned, CancellationToken token)
        {
            title = title.Trim();
            notes = notes.Trim();
            if (title.Length > 60 || notes.Length > 500 || title.Any(char.IsControl))
                throw new InvalidOperationException("名称限 60 个字符，备注限 500 个字符。");
            token.ThrowIfCancellationRequested();
            string folder = entry.DetailsFolder;
            using (Lock(folder))
            {
                CheckCurrent(folder, entry.RecordName);
                entry.CheckUnchanged();
                var record = new XElement("backup", new XAttribute("key", TimedBackupPlan.SourceKey(entry.RecordName)),
                    new XAttribute("revision", Guid.NewGuid().ToString("N")), new XAttribute("pinned", pinned),
                    new XElement("title", title), new XElement("notes", notes));
                string path = Record(folder, entry.RecordName);
                string temp = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        record.Save(stream);
                        stream.Flush(true);
                    }
                    token.ThrowIfCancellationRequested();
                    if (Revision == "") File.Move(temp, path);
                    else File.Replace(temp, path, null);
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
        }

        // The caller holds the metadata lock and has verified the document digest.
        internal static void Remove(string folder, string file, string recordName = null)
        {
            File.Delete(file);
            // The DOCX deletion succeeded even if orphaned notes cannot be removed.
            try { File.Delete(Record(folder, recordName ?? file)); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            { System.Diagnostics.Debug.WriteLine(ex); }
        }
    }
}

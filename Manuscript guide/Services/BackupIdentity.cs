using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Win32.SafeHandles;

namespace Manuscript_guide.Services
{
    // A local file identity survives a same-volume move. A copied file has another
    // identity even when its DOCX bytes are identical. Never tag the manuscript.
    internal sealed partial class BackupIdentity
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct FileInfoNative
        {
            internal uint Attributes;
            internal System.Runtime.InteropServices.ComTypes.FILETIME Creation, Access, Write;
            internal uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string path, uint access, FileShare share,
            IntPtr security, FileMode mode, uint flags, IntPtr template);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetFileInformationByHandle(SafeFileHandle handle, out FileInfoNative info);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool GetVolumeInformation(string root, IntPtr label, uint size, out uint serial,
            out uint maximum, out uint flags, IntPtr fileSystem, uint capacity);

        private static string VolumeKey(string file)
        {
            if (!GetVolumeInformation(Path.GetPathRoot(file), IntPtr.Zero, 0, out uint serial,
                out _, out _, IntPtr.Zero, 0) || serial == 0)
                throw new IOException("无法确认稿件所在磁盘，请检查磁盘连接。");
            return TimedBackupPlan.SourceKey("volume:" + serial.ToString("X8"));
        }

        private static readonly Regex ValidKey = new Regex(@"\A[A-F0-9]{24}\z");
        private readonly string path, root, fileId;
        private readonly string[] paths;
        internal string Key { get; }
        internal BackupFolders Folders { get; }
        internal string PreviousPath => paths.FirstOrDefault(p => !Same(p, path));
        internal string[] PriorFolders => paths.Select(Path.GetDirectoryName)
            .Where(p => !Same(p, Path.GetDirectoryName(path))).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        internal bool OriginalAddress => Same(Key, TimedBackupPlan.SourceKey(path));
        private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

        private BackupIdentity(string path, string root, string id, string key, string[] history, string label,
            string generation = null)
        {
            this.path = path;
            this.root = root;
            fileId = id;
            Key = key;
            paths = history;
            Folders = new BackupFolders(Path.GetDirectoryName(root), path, key, label, generation);
        }

        private static string LocalId(string path)
        {
            if (!LocalName(path) || !File.Exists(path)) return null;
            try
            {
                PackageReader.ValidateLocal(path);
                using (var handle = CreateFile(path, 0, FileShare.ReadWrite | FileShare.Delete,
                    IntPtr.Zero, FileMode.Open, 0x00200000, IntPtr.Zero))
                {
                    if (handle.IsInvalid || !GetFileInformationByHandle(handle, out var info) ||
                        info.Links != 1 || info.Volume == 0 || (info.IndexHigh | info.IndexLow) == 0 ||
                        (info.Attributes & (uint)(FileAttributes.ReparsePoint | FileAttributes.Offline)) != 0) return null;
                    return TimedBackupPlan.SourceKey($"{info.Volume:X8}{info.IndexHigh:X8}{info.IndexLow:X8}" +
                        $"{info.Creation.dwHighDateTime:X8}{info.Creation.dwLowDateTime:X8}");
                }
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is IOException || ex is UnauthorizedAccessException)
            { return null; }
        }

        private static bool LocalName(string p) => p != null && p.Length > 3 && p[1] == ':' && p[2] == '\\' &&
            p.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) && !p.Substring(2).Contains(":");

        private static bool Missing(string path)
        {
            try { File.GetAttributes(path); return false; }
            catch (FileNotFoundException) { return true; }
            catch (DirectoryNotFoundException) { return true; }
        }

        internal void CheckCurrent()
        {
            if (fileId == null || fileId != LocalId(path))
                throw new IOException("无法确认当前稿件的身份，请重新打开稿件。");
        }

        internal void RequireRegistration()
        {
            CheckCurrent();
            var record = Read(Path.Combine(root, "f-" + fileId + ".xml"));
            if ((string)record?.Attribute("key") != Key || (string)record?.Attribute("id") != fileId ||
                (string)record?.Attribute("generation") != Folders.Generation)
                throw new IOException("稿件身份登记已变化，请检查备份目录。");
            if (Folders.Generation != null) Folders.RequireOwner();
        }

        private static XElement Read(string file)
        {
            if (Missing(file)) return null;
            PackageReader.ValidateLocal(file);
            using (var input = File.OpenRead(file))
            using (var reader = XmlReader.Create(input, new XmlReaderSettings
                { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = true, MaxCharactersInDocument = 32768 }))
            {
                var record = XElement.Load(reader);
                if (record.Name != "document" || !ValidKey.IsMatch((string)record.Attribute("key") ?? "") ||
                    !ValidKey.IsMatch((string)record.Attribute("id") ?? "")) throw new InvalidDataException();
                return record;
            }
        }

        internal static BackupIdentity Resolve(string path, string recovery)
        {
            string root = Path.Combine(recovery, "Identity");
            string address = TimedBackupPlan.SourceKey(path);
            string id = LocalId(path);
            string key = address;
            string label = null;
            string generation = null;
            var history = Array.Empty<string>();
            if (LocalName(path))
            {
                try
                {
                    if (id == null && !Missing(path)) throw new IOException("无法验证本地稿件身份。");
                    var previous = Read(Path.Combine(root, "p-" + address + ".xml"));
                    var known = id == null ? previous : Read(Path.Combine(root, "f-" + id + ".xml"));
                    if (previous != null && !Same(previous.Elements("path").FirstOrDefault()?.Value, path))
                        throw new InvalidDataException();
                    if (known != null)
                    {
                        if (id != null && (string)known.Attribute("id") != id) throw new InvalidDataException();
                        key = (string)known.Attribute("key");
                        label = (string)known.Attribute("folder");
                        generation = (string)known.Attribute("generation");
                        history = known.Elements("path").Select(e => e.Value)
                            .Where(p => LocalName(p) && Same(Path.GetFullPath(p), p)).Take(16).ToArray();
                    }
                    else if (previous != null)
                    {
                        if ((string)previous.Attribute("id") == id) throw new InvalidDataException();
                        // A different file occupies an old address. Do not inherit its
                        // automatic export preference, pinned snapshots or cleanup rights.
                        key = TimedBackupPlan.SourceKey(address + ":" + id);
                    }
                }
                catch (Exception e) when (e is IOException || e is InvalidDataException || e is UnauthorizedAccessException ||
                    e is XmlException || e is ArgumentException)
                { throw new IOException("稿件身份记录不可用，已暂停关联。请核对本机备份目录。", e); }
            }
            var identity = new BackupIdentity(path, root, id, key, history, label, generation);
            // A missing registry must not turn a path reuse into proof of ownership.
            // Old v3.10 backups never had a dedicated, marked home.
            if (LocalName(path) && history.Length == 0 && identity.Folders.IsAvailable())
                throw new IOException("专属目录已存在，但缺少稿件身份记录。已暂停关联，请检查本机备份。");
            return identity;
        }

        // Word can replace the underlying file on an ordinary Save. Transfer an
        // existing association only across that observed save on the same document.
        internal bool Registered => fileId != null && paths.Length != 0;

        internal bool AfterWordSave(string savedPath)
        {
            if (!Registered || !Same(savedPath, path)) return false;
            string newId = LocalId(path);
            if (newId == null || newId == fileId) return false;
            new BackupIdentity(path, root, newId, Key, paths, Folders.Label, Folders.Generation).Remember(fileId);
            return true;
        }

        internal void Remember(string previousId = null)
        {
            if (fileId == null) return;
            if (previousId == null && paths.Length > 0 && Same(path, paths[0]))
            {
                RequireRegistration();
                return;
            }
            using (BackupDetails.Lock(root))
            {
                CheckCurrent();
                if (Folders.Generation != null) Folders.RequireOwner();
                string location = Path.Combine(root, "p-" + TimedBackupPlan.SourceKey(path) + ".xml");
                string physical = Path.Combine(root, "f-" + fileId + ".xml");
                var prior = Read(physical);
                var previous = Read(location);
                if (previousId != null && (prior != null || (string)previous?.Attribute("id") != previousId ||
                    (string)previous?.Attribute("key") != Key))
                    throw new IOException("无法确认保存前的稿件身份。");
                if (previousId == null && previous != null && (string)previous.Attribute("id") != fileId &&
                    (string)previous.Attribute("key") == Key && prior == null)
                    throw new IOException("原路径上的文件已经更换，请重新查看时间线。");
                if (prior != null && (string)prior.Attribute("key") != Key)
                    throw new IOException("稿件身份已更新，请重新打开稿件。");
                var aliases = new[] { path }.Concat(prior?.Elements("path").Select(p => p.Value) ?? paths)
                    .Distinct(StringComparer.OrdinalIgnoreCase).Take(16);
                var record = Registration(aliases);
                string physicalBackup = null;
                bool physicalUpdated = false;
                try
                {
                    physicalBackup = WriteXmlAtomicWithBackup(root, physical, record);
                    physicalUpdated = true;
                    string locBackup = WriteXmlAtomicWithBackup(root, location, record);
                    TryDeleteQuiet(locBackup);
                    TryDeleteQuiet(physicalBackup);
                }
                catch
                {
                    if (physicalUpdated)
                    {
                        try
                        {
                            if (physicalBackup != null && File.Exists(physicalBackup))
                                File.Replace(physicalBackup, physical, null);
                            else if (prior == null && File.Exists(physical))
                                File.Delete(physical);
                        }
                        catch { }
                    }
                    TryDeleteQuiet(physicalBackup);
                    throw;
                }
            }
        }

        private static string WriteXmlAtomicWithBackup(string root, string target, XElement record)
        {
            string temp = Path.Combine(root, Guid.NewGuid().ToString("N") + ".tmp");
            string backup = File.Exists(target) ? Path.Combine(root, Guid.NewGuid().ToString("N") + ".bak") : null;
            try
            {
                using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    record.Save(stream);
                    stream.Flush(true);
                }
                if (backup != null) File.Replace(temp, target, backup);
                else File.Move(temp, target);
                return backup;
            }
            finally
            {
                TryDeleteQuiet(temp);
            }
        }

        private static void TryDeleteQuiet(string file)
        {
            if (string.IsNullOrEmpty(file)) return;
            try { if (File.Exists(file)) File.Delete(file); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        private XElement Registration(System.Collections.Generic.IEnumerable<string> aliases) =>
            new XElement("document", new XAttribute("key", Key), new XAttribute("id", fileId),
                new XAttribute("volume", VolumeKey(path)),
                new XAttribute("folder", Folders.Label),
                Folders.Generation == null ? null : new XAttribute("generation", Folders.Generation),
                aliases.Select(p => new XElement("path", p)));
    }
}

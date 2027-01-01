using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace Manuscript_guide.Services
{
    // The same immutable instance accompanies all drafts of one committed generation.
    // It is deliberately not part of PluginSettings' public, serialized surface.
    internal sealed class SettingsStore
    {
        internal const int Limit = 8 * 1024 * 1024;
        private const string Changed = "配置文件已被其他窗口或程序更改。请重新加载设置后再保存。";
        private static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);
        private readonly string path;
        private readonly byte[] fingerprint;
        private readonly string recoveryName;
        private readonly bool blocked;
        internal string Warning { get; }

        private SettingsStore(string path, byte[] fingerprint, string warning = null,
            string recoveryName = null, bool blocked = false)
        {
            this.path = path;
            this.fingerprint = fingerprint;
            this.recoveryName = recoveryName;
            this.blocked = blocked;
            Warning = warning;
        }

        internal static PluginSettings Load(string path, PluginSettings fallback)
        {
            byte[] bytes;
            try { bytes = PortableInput.ReadBytes(path, Limit, "配置文件"); }
            catch (Exception ex) when (ex is FileNotFoundException || ex is DirectoryNotFoundException)
            {
                fallback.Revision = new SettingsStore(path, null);
                return fallback;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException ||
                ex is InvalidDataException || ex is System.Security.SecurityException)
            {
                // Without the original bytes even a backup cannot be verified. Fail closed.
                string cause = ex is InvalidDataException ? ex.Message : "无法读取配置文件。";
                fallback.Revision = new SettingsStore(path, null,
                    cause + "已暂停保存，原文件未改动。请检查文件后重新加载。", blocked: true);
                return fallback;
            }
            byte[] stamp = Fingerprint(bytes);
            try
            {
                var settings = SettingsManager.ParseSettings(PortableInput.Decode(bytes, "配置文件"), fallback, false);
                settings.Revision = new SettingsStore(path, stamp);
                return settings;
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is InvalidOperationException ||
                ex is ArgumentException || ex is RegexMatchTimeoutException)
            {
                string name = "settings-recovery-" + Guid.NewGuid().ToString("N") + ".json";
                fallback.Revision = new SettingsStore(path, stamp,
                    "配置文件损坏或不兼容。原文件未改动，下次保存时将在同一目录保留原件 " + name, name);
                return fallback;
            }
        }

        internal static string ReadText(string path, int limit, string label) =>
            PortableInput.ReadText(path, limit, label);

        private static byte[] Fingerprint(byte[] bytes)
        {
            using (var hash = SHA256.Create()) return hash.ComputeHash(bytes);
        }

        internal static byte[] Encode(PluginSettings settings)
        {
            string json = new JavaScriptSerializer { MaxJsonLength = Limit, RecursionLimit = 12 }.Serialize(SettingsManager.ToStorage(settings));
            byte[] bytes = Utf8.GetBytes(json);
            if (bytes.Length > Limit) throw new InvalidDataException("配置文件不能超过 8 MiB。");
            return bytes;
        }

        internal static SettingsStore Commit(string path, PluginSettings settings, SettingsStore previous)
        {
            path = Path.GetFullPath(path);
            if (previous != null && !string.Equals(path, previous.path, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException(Changed);
            if (previous?.blocked == true) throw new InvalidOperationException(previous.Warning);
            byte[] bytes = Encode(settings);
            var next = new SettingsStore(path, Fingerprint(bytes), previous?.recoveryName == null ? null :
                "损坏的配置原件已保存在同一目录的 " + previous.recoveryName);
            string folder = Path.GetDirectoryName(path);
            Directory.CreateDirectory(folder);
            // Cooperating Word processes must serialize both the comparison and the replacement.
            // OpenOrCreate + DeleteOnClose recovers from orphaned lock files after power loss,
            // while FileShare.None still blocks active concurrent writers.
            using (AcquireLock(path + ".lock"))
            {
                WriteAtomic(path, bytes, previous ?? new SettingsStore(path, null));
            }
            return next;
        }

        private static FileStream AcquireLock(string lockPath)
        {
            for (int attempt = 0; ; attempt++)
            {
                try
                {
                    if (File.Exists(lockPath) &&
                        (File.GetAttributes(lockPath) & FileAttributes.ReparsePoint) != 0)
                        throw new IOException("设置锁文件指向其他位置。");
                    return new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite,
                        FileShare.None, 1, FileOptions.DeleteOnClose);
                }
                catch (Exception ex) when ((ex is IOException || ex is UnauthorizedAccessException) && attempt < 4)
                {
                    System.Threading.Thread.Sleep(25 * (attempt + 1));
                }
            }
        }

        internal static void WriteExport(string path, byte[] bytes)
        {
            path = Path.GetFullPath(path);
            SettingsManager.CheckExportPath(path);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            WriteAtomic(path, bytes, null);
        }

        // Snapshot the destination at the moment the save dialog returns. Read a
        // bounded existing report only when the user chose to replace one.
        internal static SettingsStore CaptureExport(string path)
        {
            path = Path.GetFullPath(path);
            SettingsManager.CheckExportPath(path);
            byte[] digest = null;
            if (File.Exists(path))
            {
                using (var original = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var hash = SHA256.Create())
                {
                    if (original.Length > Limit) throw new IOException("请选择新的清单文件名。");
                    digest = hash.ComputeHash(original);
                }
            }
            return new SettingsStore(path, digest);
        }

        internal void WriteCheckedExport(byte[] bytes)
        {
            SettingsManager.CheckExportPath(path);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            WriteAtomic(path, bytes, this);
        }

        private static void WriteAtomic(string path, byte[] bytes, SettingsStore expected)
        {
            string folder = Path.GetDirectoryName(path);
            string temporary = Path.Combine(folder, ".manu-" + Guid.NewGuid().ToString("N") + ".tmp");
            bool created = false;
            try
            {
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    created = true;
                    stream.Write(bytes, 0, bytes.Length);
                    stream.Flush(true);
                }
                if (expected == null)
                {
                    if (File.Exists(path)) File.Replace(temporary, path, null);
                    else File.Move(temporary, path);
                }
                else if (expected.fingerprint == null)
                {
                    if (File.Exists(path)) throw new IOException(Changed);
                    File.Move(temporary, path);
                }
                else
                {
                    if (!File.Exists(path)) throw new IOException(Changed);
                    // Deny in-place writes until Replace while permitting the atomic rename.
                    using (var original = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                    using (var hash = SHA256.Create())
                    {
                        if (original.Length > Limit || !expected.fingerprint.SequenceEqual(hash.ComputeHash(original)))
                            throw new IOException(Changed);
                        string backup = expected.recoveryName == null ? null : Path.Combine(folder, expected.recoveryName);
                        if (backup != null && File.Exists(backup))
                            throw new IOException("恢复副本已存在，请先重新加载配置。");
                        File.Replace(temporary, path, backup);
                    }
                }
                created = false;
            }
            finally
            {
                if (created)
                {
                    try { File.Delete(temporary); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
        }
    }

}

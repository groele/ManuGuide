using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    internal static partial class DocumentBackupService
    {
        internal sealed class WordSource : IBackupSource
        {
            private readonly Word.Document document;
            internal WordSource(Word.Document document) { this.document = document; }
            public string FullName => document.FullName;
            public string Name => document.Name;
            public bool Saved => document.Saved;
            public bool ReadOnly => document.ReadOnly;
            public bool CanExportDocx =>
                (document.SaveFormat == 12 || document.SaveFormat == 16) &&
                !document.HasPassword && !document.WriteReserved &&
                document.ProtectionType == Word.WdProtectionType.wdNoProtection &&
                !document.HasVBProject && document.Signatures.Count == 0 && CanCopyUnrestricted();

            private bool CanCopyUnrestricted()
            {
                Microsoft.Office.Core.Permission permission;
                try { permission = document.Permission; }
                catch (System.Runtime.InteropServices.COMException error) when (error.ErrorCode == unchecked((int)0x80004005))
                {
                    // Word without an IRM provider can throw E_FAIL even on a blank DOCX.
                    // Avoid BuiltInDocumentProperties here. Some Word builds mark the
                    // open original dirty on read. Check the exported DocSecurity instead.
                    return AllowPermissionFallback(document.FullName) && !HasSensitivityLabel();
                }
                return permission != null && !permission.Enabled && !HasSensitivityLabel();
            }

            private bool HasSensitivityLabel()
            {
                dynamic custom = document.CustomDocumentProperties;
                foreach (dynamic property in custom)
                    if (((string)property.Name).StartsWith("MSIP_Label_", StringComparison.OrdinalIgnoreCase)) return true;
                return false;
            }

            public string ExportFlatOpc() => document.WordOpenXML;
        }

        internal static bool IsCloudPath(string name) =>
            Uri.TryCreate(name, UriKind.Absolute, out Uri uri) &&
            (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp);

        // An unavailable IRM provider is common on personal installations. Do not
        // infer that an enterprise library authorizes an unprotected local export.
        internal static bool AllowPermissionFallback(string path)
        {
            if (!Uri.TryCreate(path, UriKind.Absolute, out Uri uri)) return false;
            return (uri.IsFile && !uri.IsUnc) ||
                (uri.Scheme == Uri.UriSchemeHttps && uri.IsDefaultPort && uri.UserInfo.Length == 0 &&
                 string.Equals(uri.Host, "d.docs.live.net", StringComparison.OrdinalIgnoreCase));
        }

        internal static string RecoveryDirectory => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ManuGuide", "Backups");

        internal static Task<string> CreateAsync(Word.Document document, CancellationToken token) =>
            CreateAsync(new WordSource(document), RecoveryDirectory, token, operation: BackupOperation.Repair);

        internal static Task<string> CreateManualAsync(Word.Document document, CancellationToken token) =>
            CreateAsync(new WordSource(document), RecoveryDirectory, token, true);

        internal static async Task<string> CreateAsync(IBackupSource source, string recoveryDirectory,
            CancellationToken token, bool preserveOriginal = false, TimedBackupPlan timed = null,
            BackupOperation? operation = null, bool liveSnapshot = false)
        {
            token.ThrowIfCancellationRequested();
            if (source.ReadOnly) throw new IOException("当前文档为只读。");
            string path = source.FullName;
            bool cloud = IsCloudPath(path);
            if (!cloud && (string.IsNullOrWhiteSpace(path) || !Path.IsPathRooted(path)))
                throw new IOException("文档尚无文件路径，请先保存文档。");

            // All Word calls stay on the caller's STA. Never save, rename or download a cloud original.
            string flatOpc = null;
            string name = source.Name;
            bool saved = source.Saved;
            bool docx = name != null && name.EndsWith(".docx", StringComparison.OrdinalIgnoreCase);
            bool snapshot = timed != null || cloud || !saved || liveSnapshot;
            if (!cloud && docx)
            {
                ReadVersion(path);
                if (!source.CanExportDocx) throw new IOException("当前文档不支持创建备份。");
            }
            if (timed != null && !timed.Matches(path))
                throw new IOException("文档路径已改变，请重新设置定时备份。");
            if (string.IsNullOrEmpty(name) || name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new IOException("文档名称无法用于本地备份。");
            if (snapshot)
            {
                if (!string.Equals(Path.GetExtension(name), ".docx", StringComparison.OrdinalIgnoreCase) ||
                    !source.CanExportDocx)
                    throw new IOException("快照备份仅支持无密码、未受保护且不含宏或签名的普通 .docx 文档。");
            }

            token.ThrowIfCancellationRequested();
            if (snapshot)
            {
                flatOpc = source.ExportFlatOpc();
                if (string.IsNullOrEmpty(flatOpc)) throw new InvalidDataException("Word 未能导出完整文档。");
            }
            token.ThrowIfCancellationRequested();
            string stem = Path.GetFileNameWithoutExtension(name);
            if (stem.Length > 48) stem = stem.Substring(0, char.IsHighSurrogate(stem[47]) ? 47 : 48);
            bool indexed = timed == null && docx;
            var identity = timed == null ? BackupIdentity.Resolve(path, recoveryDirectory) : null;
            string destination = timed?.Folder ?? (preserveOriginal ? identity.Folders.Manual : identity.Folders.Points);
            string marker = operation == BackupOperation.Formatting ? "_F_" :
                operation == BackupOperation.Restore ? "_R_" : preserveOriginal ? "_M_" : "_B_";
            // Reserve the final digest's space before choosing a MAX_PATH-safe directory.
            const string digestSuffix = "000000000000000000000000.docx";
            string fileName = stem + "_backup_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture)
                + "_" + Guid.NewGuid().ToString("N").Substring(0, 8)
                + (indexed ? marker + identity.Key + "_" + digestSuffix :
                    Path.GetExtension(name));
            string target = null, temp = null;
            FileInfo version = null;
            FileStream staged = null;
            bool published = false;
            try
            {
                await Task.Run(() =>
                {
                    token.ThrowIfCancellationRequested();
                    if (!snapshot) version = ReadVersion(path);
                    // Keep exclusive access across the STA validation. Otherwise a
                    // sync client can replace or truncate the verified temporary file.
                    if (timed != null)
                    {
                        fileName = timed.NextFileName(flatOpc);
                        if (fileName == null) return;
                    }
                    // Stage privately under the same recovery root. Only publish into
                    // the verified manuscript folder, never beside the source.
                    string staging = timed?.Folder ?? identity.Folders.Root;
                    if (identity != null) identity.Folders.IsAvailable();
                    Directory.CreateDirectory(staging);
                    PackageReader.ValidateLocal(staging);
                    target = Path.Combine(destination, fileName);
                    int suffix = fileName.LastIndexOf("_backup_", StringComparison.Ordinal);
                    if (target.Length >= 260 && suffix > 0)
                        target = Path.Combine(destination, "mg" + fileName.Substring(suffix));
                    // Timed filenames append a 24-char digest and ".docx" (+29 chars) via VerifiedPath.
                    int finalLength = target.Length + (timed != null ? 29 : 0);
                    if (finalLength >= 260)
                        throw new IOException("备份路径过长，无法生成可识别的副本。");
                    temp = Path.Combine(staging, Guid.NewGuid().ToString("N") + ".part");
                    staged = new FileStream(temp, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                    var binaries = snapshot ? WritePackage(flatOpc, staged, token) : null;
                    if (!snapshot) CopyLocal(path, version, staged, token);
                    staged.Flush(true);
                    token.ThrowIfCancellationRequested();
                    if (snapshot)
                    {
                        staged.Position = 0;
                        ValidatePackage(staged, binaries, token);
                        if (timed != null) target = timed.VerifiedPath(fileName, staged);
                    }
                    if (indexed && target.EndsWith(digestSuffix, StringComparison.Ordinal))
                    {
                        staged.Position = 0;
                        target = target.Substring(0, target.Length - digestSuffix.Length) + TimedBackupPlan.Digest(staged) + ".docx";
                    }
                }, token);

                token.ThrowIfCancellationRequested();
                if (staged == null) return null; // Already have this verified snapshot.
                if ((snapshot && !source.CanExportDocx) || source.FullName != path ||
                    source.Saved != saved || source.ReadOnly)
                    throw new IOException("备份期间文档状态或路径改变，请重新扫描。");
                token.ThrowIfCancellationRequested();
                await Task.Run(() =>
                {
                    if (!snapshot) VerifyVersion(path, version);
                    token.ThrowIfCancellationRequested();
                    timed?.CheckSource();
                    if (identity != null)
                    {
                        if (docx && !cloud) identity.CheckCurrent();
                        identity.Remember();
                        identity.Folders.Prepare(destination);
                        identity.Folders.RequireOwner();
                    }
                    token.ThrowIfCancellationRequested();
                    staged.Dispose();
                    File.Move(temp, target);
                }, token);
                published = true;
                return target;
            }
            finally
            {
                if (staged != null && !published)
                {
                    staged.Dispose();
                    try { if (File.Exists(temp)) File.Delete(temp); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
        }

        private static FileInfo ReadVersion(string path)
        {
            var info = new FileInfo(path);
            info.Refresh();
            if (!info.Exists || info.Length == 0)
                throw new IOException("本地源文件不存在、不可读或为空，无法建立备份。");
            return info;
        }

        private static void VerifyVersion(string path, FileInfo expected)
        {
            var current = ReadVersion(path);
            if (current.Length != expected.Length || current.LastWriteTimeUtc != expected.LastWriteTimeUtc ||
                current.CreationTimeUtc != expected.CreationTimeUtc)
                throw new IOException("本地源文件在备份期间已变化，请重新扫描。");
        }

        private static void CopyLocal(string path, FileInfo version, Stream output, CancellationToken token)
        {
            using (var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                byte[] buffer = new byte[81920];
                int count;
                while ((count = input.Read(buffer, 0, buffer.Length)) > 0)
                {
                    token.ThrowIfCancellationRequested();
                    output.Write(buffer, 0, count);
                }
                if (output.Length != version.Length || input.Length != version.Length)
                    throw new IOException("本地文档为空或在复制过程中发生变化。");
            }
        }

        private const string Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

        private const string OfficeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

        private const string MainType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

        private static XmlReaderSettings ReaderSettings() =>
            new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
    }
}

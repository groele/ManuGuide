using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    internal interface IBackupSource
    {
        string FullName { get; }
        string Name { get; }
        bool Saved { get; }
        bool ReadOnly { get; }
        bool CanExportDocx { get; }
        void Save();
        string ExportFlatOpc();
    }

    internal static class DocumentBackupService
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

            public void Save() { document.Save(); }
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
            CreateAsync(new WordSource(document), RecoveryDirectory, token);

        internal static Task<string> CreateManualAsync(Word.Document document, CancellationToken token) =>
            CreateAsync(new WordSource(document), RecoveryDirectory, token, true);

        internal static async Task<string> CreateAsync(IBackupSource source, string recoveryDirectory,
            CancellationToken token, bool preserveOriginal = false, TimedBackupPlan timed = null)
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
            bool snapshot = timed != null || cloud || (preserveOriginal && !saved);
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
            else if (!saved)
            {
                // Save() can silently recreate a deleted or moved file. Never
                // initiate it when the local source is no longer accessible.
                await Task.Run(() => ReadVersion(path), token);
                token.ThrowIfCancellationRequested();
                if (source.FullName != path || source.ReadOnly || source.Saved)
                    throw new IOException("备份前文档状态或路径改变，请重新扫描。");
                source.Save();
                saved = true;
                if (!source.Saved || source.FullName != path)
                    throw new IOException("保存未完成或保存位置已变更，请重新扫描。");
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
            bool indexed = timed == null && Path.GetExtension(name).Equals(".docx", StringComparison.OrdinalIgnoreCase);
            // Reserve the final digest's space before choosing a MAX_PATH-safe directory.
            const string digestSuffix = "000000000000000000000000.docx";
            string fileName = stem + "_backup_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture)
                + "_" + Guid.NewGuid().ToString("N").Substring(0, 8)
                + (indexed ? (preserveOriginal ? "_M_" : "_B_") + TimedBackupPlan.SourceKey(path) + "_" + digestSuffix :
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
                    staged = OpenTemporary(cloud || timed != null ? null : Path.GetDirectoryName(path),
                        timed?.Folder ?? recoveryDirectory, fileName, out target, out temp);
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
                    if (File.Exists(temp)) File.Delete(temp);
                }
            }
        }

        private static FileStream OpenTemporary(string preferred, string recovery, string fileName,
            out string target, out string temp)
        {
            // Only a failure to create the destination is recoverable. Source
            // read errors and integrity failures must never trigger a retry.
            if (!string.IsNullOrEmpty(preferred))
            {
                try
                {
                    target = Path.Combine(preferred, fileName);
                    temp = target + ".part";
                    if (temp.Length < 260)
                        return new FileStream(temp, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException ||
                    ex is System.Security.SecurityException) { }
            }
            if (string.IsNullOrEmpty(recovery) || !Path.IsPathRooted(recovery))
                throw new IOException("未找到本地备份目录。");
            Directory.CreateDirectory(recovery);
            target = Path.Combine(recovery, fileName);
            int marker = fileName.LastIndexOf("_backup_", StringComparison.Ordinal);
            if (target.Length + 5 >= 260 && marker > 0)
                target = Path.Combine(recovery, "mg" + fileName.Substring(marker));
            if (target.Length + 5 >= 260)
                target = Path.Combine(recovery, "mg_" + Guid.NewGuid().ToString("N") + Path.GetExtension(fileName));
            temp = target + ".part";
            return new FileStream(temp, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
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

        internal static byte[] ComparisonSnapshot(string xml, CancellationToken token)
        {
            using (var stream = new MemoryStream())
            {
                var binaries = WritePackage(xml, stream, token);
                if (stream.Length > ManuscriptVersionStore.MaxDocument)
                    throw new InvalidOperationException("当前稿件超过 64 MiB，无法在面板中比较。");
                stream.Position = 0;
                ValidatePackage(stream, binaries, token);
                return stream.ToArray();
            }
        }

        // Stream each part directly into the ZIP. In particular do not build a second DOM
        // or allocate a decoded copy of every embedded figure alongside Word's BSTR.
        private static Dictionary<string, byte[]> WritePackage(string xml, Stream destination, CancellationToken token)
        {
            XNamespace types = "http://schemas.openxmlformats.org/package/2006/content-types";
            var manifest = new XElement(types + "Types");
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var binaries = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            byte[] buffer = new byte[81920];
            using (var archive = new ZipArchive(destination, ZipArchiveMode.Create, true))
            using (var reader = XmlReader.Create(new StringReader(xml), ReaderSettings()))
            {
                reader.MoveToContent();
                reader.ReadStartElement("package", Pkg);
                while (reader.MoveToContent() == XmlNodeType.Element)
                {
                    token.ThrowIfCancellationRequested();
                    string name = reader.GetAttribute("name", Pkg);
                    string type = reader.GetAttribute("contentType", Pkg);
                    if (!reader.IsStartElement("part", Pkg) || string.IsNullOrEmpty(name) || !name.StartsWith("/", StringComparison.Ordinal) ||
                        string.IsNullOrEmpty(type) || !seen.Add(name) || name.Contains("\\") || name.Contains("//") ||
                        name.Split('/').Any(x => x == ".." || x == ".") || name.Equals("/[Content_Types].xml", StringComparison.OrdinalIgnoreCase) ||
                        name.StartsWith("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("/docMetadata/LabelInfo.xml", StringComparison.OrdinalIgnoreCase) ||
                        name.EndsWith("/vbaProject.bin", StringComparison.OrdinalIgnoreCase) ||
                        type.IndexOf("classificationlabels", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        type.IndexOf("digital-signature", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        type.IndexOf("vbaProject", StringComparison.OrdinalIgnoreCase) >= 0)
                        throw new InvalidDataException("文档快照包含无效或不受支持的部件。");
                    manifest.Add(new XElement(types + "Override", new XAttribute("PartName", name), new XAttribute("ContentType", type)));
                    reader.ReadStartElement("part", Pkg);
                    bool binary = reader.IsStartElement("binaryData", Pkg);
                    if (!binary && type.StartsWith("image/", StringComparison.OrdinalIgnoreCase) &&
                        !type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("文档快照中的图片缺少二进制数据。");
                    var entry = archive.CreateEntry(name.Substring(1), binary ? CompressionLevel.NoCompression : CompressionLevel.Fastest);
                    using (Stream stream = entry.Open())
                    {
                        if (name.Equals("/docProps/app.xml", StringComparison.OrdinalIgnoreCase) ||
                            name.Equals("/docProps/custom.xml", StringComparison.OrdinalIgnoreCase) ||
                            name.Equals("/word/settings.xml", StringComparison.OrdinalIgnoreCase))
                        {
                            reader.ReadStartElement("xmlData", Pkg);
                            reader.MoveToContent();
                            var properties = (XElement)XNode.ReadFrom(reader);
                            CheckExportMetadata(properties);
                            properties.Save(stream, SaveOptions.DisableFormatting);
                            reader.MoveToContent();
                            reader.ReadEndElement();
                        }
                        else if (binary)
                        {
                            using (var digest = SHA256.Create())
                            {
                                int count;
                                long length = 0;
                                while ((count = reader.ReadElementContentAsBase64(buffer, 0, buffer.Length)) != 0)
                                {
                                    token.ThrowIfCancellationRequested();
                                    stream.Write(buffer, 0, count);
                                    digest.TransformBlock(buffer, 0, count, buffer, 0);
                                    length += count;
                                }
                                if (length == 0) throw new InvalidDataException("文档快照包含空的二进制部件。");
                                digest.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                                binaries.Add(name, digest.Hash);
                            }
                        }
                        else
                        {
                            reader.ReadStartElement("xmlData", Pkg);
                            if (reader.MoveToContent() != XmlNodeType.Element) throw new InvalidDataException("快照部件为空。");
                            using (var writer = XmlWriter.Create(stream, new XmlWriterSettings { Indent = false }))
                                writer.WriteNode(reader, true);
                            reader.MoveToContent();
                            reader.ReadEndElement();
                        }
                    }
                    reader.MoveToContent();
                    reader.ReadEndElement();
                }
                reader.ReadEndElement();
                if (reader.MoveToContent() != XmlNodeType.None) throw new InvalidDataException("快照结尾异常。");
                using (Stream stream = archive.CreateEntry("[Content_Types].xml").Open())
                    manifest.Save(stream, SaveOptions.DisableFormatting);
            }
            return binaries;
        }

        private static void CheckExportMetadata(XElement properties)
        {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            foreach (var item in properties.Elements())
            {
                var enforced = (string)item.Attribute(w + "enforcement");
                if ((item.Name.LocalName == "DocSecurity" && item.Value.Trim() != "0") ||
                    (item.Name.LocalName == "property" && ((string)item.Attribute("name") ?? "")
                        .StartsWith("MSIP_Label_", StringComparison.OrdinalIgnoreCase)) ||
                    item.Name == w + "writeProtection" ||
                    (item.Name == w + "documentProtection" && enforced != null &&
                     enforced != "0" && enforced != "false" && enforced != "off"))
                    throw new InvalidDataException("不能为受保护或带敏感度标签的文档导出未加密副本。");
            }
        }

        private static void ValidatePackage(Stream file, Dictionary<string, byte[]> binaries, CancellationToken token)
        {
            using (Package package = Package.Open(file, FileMode.Open, FileAccess.Read))
            {
                var document = package.GetRelationshipsByType(OfficeRel).SingleOrDefault();
                if (document == null || document.TargetMode != TargetMode.Internal)
                    throw new InvalidDataException("备份缺少主文档关系。");
                var main = package.GetPart(PackUriHelper.ResolvePartUri(document.SourceUri, document.TargetUri));
                const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                using (Stream stream = main.GetStream(FileMode.Open, FileAccess.Read))
                using (var reader = XmlReader.Create(stream, ReaderSettings()))
                {
                    if (main.Uri.OriginalString != "/word/document.xml" || main.ContentType != MainType || !reader.IsStartElement("document", word) ||
                        !reader.ReadToDescendant("body", word))
                        throw new InvalidDataException("备份缺少 Word 正文。");
                    const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.NodeType != XmlNodeType.Element || !reader.HasAttributes) continue;
                        // A valid .rels file can still be missing the reference
                        // named by an embedded picture or object in document.xml.
                        string id;
                        switch (reader.LocalName)
                        {
                            case "blip":
                            case "svgBlip":
                                id = reader.GetAttribute("embed", rel);
                                break;
                            case "imagedata":
                            case "OLEObject":
                                id = reader.GetAttribute("id", rel);
                                break;
                            default:
                                continue;
                        }
                        if (id != null && (id.Length == 0 || !main.RelationshipExists(id)))
                            throw new InvalidDataException("备份缺少正文图片或嵌入对象的关联。");
                    }
                }
                CheckTargets(package, package.GetRelationships(), token);
                byte[] buffer = new byte[81920];
                foreach (PackagePart part in package.GetParts())
                {
                    token.ThrowIfCancellationRequested();
                    if (!PackUriHelper.IsRelationshipPartUri(part.Uri))
                        CheckTargets(package, part.GetRelationships(), token);
                    if (!binaries.TryGetValue(part.Uri.OriginalString, out byte[] expected)) continue;
                    using (var input = part.GetStream(FileMode.Open, FileAccess.Read))
                    using (var digest = SHA256.Create())
                    {
                        int count;
                        while ((count = input.Read(buffer, 0, buffer.Length)) != 0)
                        {
                            token.ThrowIfCancellationRequested();
                            digest.TransformBlock(buffer, 0, count, buffer, 0);
                        }
                        digest.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                        if (!digest.Hash.SequenceEqual(expected))
                            throw new InvalidDataException("备份中的图片或嵌入对象未通过内容校验。");
                    }
                    binaries.Remove(part.Uri.OriginalString);
                }
                if (binaries.Count != 0) throw new InvalidDataException("备份缺少图片或嵌入对象。");
            }
        }

        private static void CheckTargets(Package package, IEnumerable<PackageRelationship> relationships, CancellationToken token)
        {
            foreach (var relationship in relationships)
            {
                token.ThrowIfCancellationRequested();
                if (relationship.TargetMode == TargetMode.Internal &&
                    !package.PartExists(PackUriHelper.ResolvePartUri(relationship.SourceUri, relationship.TargetUri)))
                    throw new InvalidDataException("备份中的文档部件不完整。");
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    // Only version validation matches internal relationship targets against the ZIP index.
    // No external relationship is followed and the error surface never exposes system paths.
    public static class PackageReader
    {
        private const int MaxText = 2000000, MaxWordBytes = 64 * 1024 * 1024;
        private const int MaxXml = 16 * 1024 * 1024, MaxEntries = 4096;
        private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string Strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        private const string Changed = "文件在检查期间发生变化，请保存后重新检查。";
        private const string Unavailable = "无法读取文件。请确认文件存在、已保存到本机且未被占用。";
        private const string Unsupported = "请选择本地 .docx 或 UTF-8 .txt 文件。";
        private const string TooLarge = "文件超过本地读取上限，请分拆或提供精简副本。";
        private const string InvalidWord = "无法安全解析 Word 主文档。请核对文件格式、保护及加密状态。";
        private const string Fields = "检测到未解析的域代码或字段结构不完整，请检查域结果。";

        private const string Revisions = "主文档含未决修订，无法确认可见版本。请使用已核定的副本。";
        private const string Partial = "主文档含未展开的可选正文，请在 Word 中核对可见内容。";

        private sealed class Rejected : Exception
        {
            internal Rejected(string message) : base(message) { }
        }

        // Kept only in memory for local checks. Retains no parsed text, document
        // content or open file handles, and is never part of the exported evidence.
        internal sealed class FileStamp
        {
            private readonly string path;
            private readonly long length;
            private readonly DateTime modified;
            private readonly byte[] digest;

            internal FileStamp(string path, long length, DateTime modified, byte[] digest)
            {
                this.path = path;
                this.length = length;
                this.modified = modified;
                this.digest = (byte[])digest.Clone();
            }

            internal bool SameVersion(FileStamp other) => other != null &&
                string.Equals(path, other.path, StringComparison.OrdinalIgnoreCase) &&
                length == other.length && modified == other.modified && digest.SequenceEqual(other.digest);

            // Only a prefilter. Matching timestamps do not prove that content is current.
            internal bool MetadataCurrent(CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    EnsureLocal(path);
                    var f = new FileInfo(path);
                    return f.Length == length && f.LastWriteTimeUtc == modified;
                }
                catch (Exception error) when (ReadFailure(error)) { return false; }
            }

            internal bool StillCurrent(CancellationToken token)
            {
                if (!MetadataCurrent(token)) return false;
                try
                {
                    // Existing Word writers may remain open. Block a rename only during
                    // this short read, then dispose before returning to the caller.
                    using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    {
                        byte[] current = Digest(stream, length, null, token);
                        return digest.SequenceEqual(current) && MetadataCurrent(token);
                    }
                }
                catch (Exception error) when (ReadFailure(error)) { return false; }
            }
        }

        internal sealed class Snapshot
        {
            internal readonly string Path;
            internal readonly string Text;
            internal readonly DocumentEvidence Evidence;
            internal readonly FileStamp Stamp;

            internal Snapshot(string path, string text, FileStamp stamp, DocumentEvidence evidence)
            {
                Path = path;
                Text = text;
                Evidence = evidence;
                Stamp = stamp;
            }

            internal bool MetadataCurrent(CancellationToken token) => Stamp.MetadataCurrent(token);
            internal bool StillCurrent(CancellationToken token) => Stamp.StillCurrent(token);
            internal bool StillCurrent() => StillCurrent(CancellationToken.None);
        }

        // Hash the entire original file including DOCX parts outside the visible story.
        // Capture into the caller's bounded buffer once, or use a single small buffer
        // for revalidation. A growing input cannot extend the read past its original size.
        private static byte[] Digest(FileStream file, long expected, byte[] capture, CancellationToken token)
        {
            const int block = 65536;
            token.ThrowIfCancellationRequested();
            if (file.Length != expected) throw new Rejected(Changed);
            var bytes = capture ?? new byte[(int)Math.Min(expected, block)];
            using (var hash = SHA256.Create())
            {
                for (int offset = 0; offset < expected;)
                {
                    token.ThrowIfCancellationRequested();
                    int start = capture == null ? 0 : offset;
                    int count = file.Read(bytes, start, (int)Math.Min(expected - offset, block));
                    if (count == 0) throw new Rejected(Changed);
                    hash.TransformBlock(bytes, start, count, bytes, start);
                    offset += count;
                }
                token.ThrowIfCancellationRequested();
                if (file.Length != expected) throw new Rejected(Changed);
                hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                return hash.Hash;
            }
        }

        // A string-only consumer cannot display the scope warnings carried by a snapshot.
        public static string ReadText(string path, CancellationToken token)
        {
            var snapshot = Read(path, token);
            if (snapshot.Evidence.Partial) throw new InvalidDataException(Partial);
            if (snapshot.Evidence.Revisions > 0) throw new InvalidDataException(Revisions);
            if (!snapshot.StillCurrent(token)) throw new InvalidDataException(Changed);
            return snapshot.Text;
        }

        internal static void ValidateLocal(string path)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(path)) throw new Rejected(Unsupported);
                EnsureLocal(Path.GetFullPath(path));
            }
            catch (Exception error) when (ReadFailure(error))
            { throw new InvalidDataException("仅支持明确选择的本地可用文件。请检查文件路径、可用性及读取权限。"); }
        }

        internal static Snapshot Read(string path, CancellationToken token,
            List<PackageFinding> privacy = null)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                if (string.IsNullOrWhiteSpace(path) || path.StartsWith(@"\\", StringComparison.Ordinal) ||
                    path.StartsWith("//", StringComparison.Ordinal)) throw new Rejected(Unsupported);
                string full = Path.GetFullPath(path);
                bool txt = string.Equals(Path.GetExtension(full), ".txt", StringComparison.OrdinalIgnoreCase);
                if (!txt && !string.Equals(Path.GetExtension(full), ".docx", StringComparison.OrdinalIgnoreCase))
                    throw new Rejected(Unsupported);
                EnsureLocal(full);
                var info = new FileInfo(full);
                long length = info.Length;
                DateTime stamp = info.LastWriteTimeUtc;
                if (length > (txt ? 4L * MaxText + 3 : MaxWordBytes)) throw new Rejected(TooLarge);
                string text;
                DocumentEvidence evidence;
                // Parse the exact bytes we hashed. Do not keep the user's document
                // locked during XML parsing, and never retain this buffer in Snapshot.
                var bytes = new byte[(int)length];
                byte[] digest;
                using (var file = new FileStream(full, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                    digest = Digest(file, length, bytes, token);
                using (var stream = new MemoryStream(bytes, false))
                {
                    if (txt)
                    {
                        text = ReadUtf8(stream, token);
                        evidence = new DocumentEvidence("TXT", null, null, null, null, null, null, null);
                    }
                    else text = ReadWord(stream, token, out evidence, privacy: privacy);
                }
                token.ThrowIfCancellationRequested();
                // Even a wholly unresolved alternative carries an explicit coverage result.
                // ReadText still rejects it because a string alone cannot convey that limit.
                if (!evidence.Partial && string.IsNullOrWhiteSpace(text))
                    throw new Rejected("未读取到可核对的主文档文字。");
                if (text.IndexOfAny(new[] { '\u0013', '\u0014', '\u0015', '\0' }) >= 0 ||
                    text.IndexOf("CSL_CITATION", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("CSL_BIBLIOGRAPHY", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("ADDIN EN.", StringComparison.OrdinalIgnoreCase) >= 0)
                    throw new Rejected(Fields);
                var snapshot = new Snapshot(full, text, new FileStamp(full, length, stamp, digest), evidence);
                // Audit callers perform a full byte check after their last assessment.
                if (!snapshot.MetadataCurrent(token)) throw new Rejected(Changed);
                return snapshot;
            }
            catch (Rejected error) { throw new InvalidDataException(error.Message); }
            catch (DecoderFallbackException) { throw new InvalidDataException("无法按 UTF-8 解码，请检查文件编码。"); }
            catch (Exception error) when (error is InvalidDataException || error is XmlException)
            { throw new InvalidDataException(InvalidWord); }
            catch (Exception error) when (ReadFailure(error)) { throw new InvalidDataException(Unavailable); }
        }

        private static bool ReadFailure(Exception error) =>
            error is IOException || error is UnauthorizedAccessException || error is ArgumentException ||
            error is SecurityException || error is NotSupportedException || error is CryptographicException || error is Rejected;

        private static void EnsureLocal(string path)
        {
            // Check from the root down, before reading through any junction.
            if (path.Length < 4 || path[1] != ':' || path[2] != '\\' || path.IndexOf(':', 2) >= 0)
                throw new Rejected(Unsupported);
            string root = path.Substring(0, 3);
            var kind = new DriveInfo(root).DriveType;
            if (kind != DriveType.Fixed && kind != DriveType.Removable) throw new Rejected(Unsupported);
            const FileAttributes unavailable = FileAttributes.ReparsePoint | FileAttributes.Offline |
                (FileAttributes)0x40000 | (FileAttributes)0x400000;
            string current = root;
            foreach (var part in path.Substring(root.Length).Split('\\'))
            {
                current = Path.Combine(current, part);
                if ((File.GetAttributes(current) & unavailable) != 0)
                    throw new Rejected("跳过链接、离线或按需下载的文件。请另存本地副本。");
            }
        }

        private static string ReadUtf8(Stream stream, CancellationToken token)
        {
            var result = new StringBuilder();
            using (var reader = new StreamReader(stream, new UTF8Encoding(true, true), false, 8192, true))
            {
                var buffer = new char[8192];
                int count;
                while ((count = reader.Read(buffer, 0, buffer.Length)) != 0)
                {
                    token.ThrowIfCancellationRequested();
                    if (result.Length + count > MaxText) throw new Rejected(TooLarge);
                    result.Append(buffer, 0, count);
                }
            }
            return result.ToString();
        }

        // Version history retains the complete file. A text comparison projects tracked
        // insertions and deletions to the final text without accepting edits in Word.
        internal static string VersionText(byte[] source, CancellationToken token, bool validateOnly = false)
        {
            try
            {
                token.ThrowIfCancellationRequested();
                if (source.Length > MaxWordBytes) throw new Rejected(TooLarge);
                using (var stream = new MemoryStream(source, false))
                    return ReadWord(stream, token, out _, source, validateOnly);
            }
            catch (Rejected e) { throw new InvalidOperationException(e.Message); }
            catch (Exception e) when (ReadFailure(e) || e is InvalidDataException || e is XmlException)
            { throw new InvalidOperationException(InvalidWord); }
        }

        private static string ReadWord(Stream stream, CancellationToken token, out DocumentEvidence evidence,
            byte[] package = null, bool validateOnly = false, List<PackageFinding> privacy = null)
        {
            evidence = null;
            bool version = package != null;
            if (stream.ReadByte() == 0xd0 && stream.ReadByte() == 0xcf)
                throw new Rejected("文件可能已加密或使用旧版 Word 格式，请提供可读的 .docx 副本。");
            // Bound central-directory allocation before ZipArchive enumerates entries.
            int n = (int)Math.Min(stream.Length, 65557);
            byte[] tail = new byte[n];
            stream.Position = stream.Length - n;
            for (int offset = 0; offset < n;)
            {
                int count = stream.Read(tail, offset, n - offset);
                if (count == 0) throw new Rejected(Changed);
                offset += count;
            }
            int end = n - 22;
            while (end >= 0 && (BitConverter.ToUInt32(tail, end) != 0x06054b50 ||
                BitConverter.ToUInt16(tail, end + 20) != n - end - 22)) end--;
            if (end < 0) throw new Rejected(InvalidWord);
            if (BitConverter.ToUInt16(tail, end + 10) > MaxEntries ||
                BitConverter.ToUInt32(tail, end + 12) > 4 * 1024 * 1024) throw new Rejected(TooLarge);

            stream.Position = 0;
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, true))
            {
                if (zip.Entries.Count > MaxEntries) throw new Rejected(TooLarge);
                var links = version ? VersionPackage.Check(zip, package, package.Length - n + end, token) : null;
                ZipArchiveEntry body = null;
                foreach (var entry in zip.Entries)
                {
                    token.ThrowIfCancellationRequested();
                    if (!string.Equals(entry.FullName, "word/document.xml", StringComparison.OrdinalIgnoreCase)) continue;
                    if (body != null) throw new Rejected(InvalidWord);
                    body = entry;
                }
                if (body == null) throw new Rejected(InvalidWord);
                if (body.Length > MaxXml) throw new Rejected(TooLarge);
                // Optional checks inspect the same saved bytes as the primary story.
                // Never read unrelated parts during version recovery or plain text checks.
                var sections = privacy != null && !version ? new HeaderFooterPrivacy.SectionLinks() : null;
                var options = new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit,
                    MaxCharactersInDocument = MaxXml, IgnoreProcessingInstructions = true, IgnoreComments = true };
                using (var data = body.Open())
                using (var reader = XmlReader.Create(data, options))
                {
                    if (!validateOnly)
                    {
                        string text = Story(reader, token, version, links, out evidence, sections);
                        if (sections != null)
                        {
                            privacy.AddRange(DocxPrivacy.Inspect(zip, token));
                            privacy.AddRange(HeaderFooterPrivacy.Inspect(zip, token, sections));
                        }
                        return text;
                    }
                    reader.MoveToContent();
                    if (reader.LocalName != "document" || reader.NamespaceURI != W && reader.NamespaceURI != Strict)
                        throw new Rejected(InvalidWord);
                    string ns = reader.NamespaceURI;
                    bool bodySeen = false;
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.Depth > 128) throw new Rejected(TooLarge);
                        VersionPackage.CheckLinks(reader, links);
                        if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1 &&
                            reader.LocalName == "body" && reader.NamespaceURI == ns)
                        {
                            if (bodySeen) throw new Rejected(InvalidWord);
                            bodySeen = true;
                        }
                    }
                    if (!bodySeen) throw new Rejected(InvalidWord);
                    return null;
                }
            }
        }

        // Versioning preserves every part. Verify the complete file before it can enter
        // history or be restored, without extracting the archive or opening external URIs.
        private static class VersionPackage
        {
            private const string Manifest = "[Content_Types].xml", Root = "_rels/.rels", Main = "word/document.xml";
            private const string PackageNs = "http://schemas.openxmlformats.org/package/2006/";
            private const string StrictNs = "http://purl.oclc.org/ooxml/package/";
            private const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            private const string StrictOffice = "http://purl.oclc.org/ooxml/officeDocument/relationships";
            private const string DocumentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
            private const string RelType = "application/vnd.openxmlformats-package.relationships+xml";
            private const string Missing = "稿件的内部部件、图片或关系缺失，请在 Word 中检查并另存为 DOCX。";
            private const string Macros = "版本管理仅支持无宏的 DOCX 稿件。";
            private const string Broken = "稿件压缩数据不完整或校验失败，请检查原文件。";
            private const int MaxExpanded = 256 * 1024 * 1024, MaxMetadata = 4 * 1024 * 1024;
            private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
            private static readonly uint[] CrcTable = BuildTable();

            internal static HashSet<string> Check(ZipArchive zip, byte[] file, int end, CancellationToken token)
            {
                var entries = new Dictionary<string, ZipArchiveEntry>(Names);
                var paths = new HashSet<string>(Names);
                var scratch = new byte[65536];
                long expanded = 0;
                // .NET Framework ZipArchive does not expose the CRC. Read the bounded central
                // directory in archive order and compare both metadata and uncompressed bytes.
                uint start = BitConverter.ToUInt32(file, end + 16);
                if (BitConverter.ToUInt32(file, end + 4) != 0 ||
                    BitConverter.ToUInt16(file, end + 8) != zip.Entries.Count ||
                    BitConverter.ToUInt16(file, end + 10) != zip.Entries.Count ||
                    (long)start + BitConverter.ToUInt32(file, end + 12) != end) throw new Rejected(Broken);
                int pos = (int)start;
                foreach (var entry in zip.Entries)
                {
                    token.ThrowIfCancellationRequested();
                    if ((expanded += entry.Length) > MaxExpanded) throw new Rejected(TooLarge);
                    bool directory = entry.FullName.EndsWith("/", StringComparison.Ordinal);
                    string name = Part(directory ? entry.FullName.Substring(0, entry.FullName.Length - 1) : entry.FullName);
                    if (!paths.Add(name) || directory && entry.Length != 0) throw new Rejected(InvalidWord);
                    if (Names.Equals(name, Main) && entry.Length > MaxXml ||
                        (Names.Equals(name, Manifest) || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) &&
                        entry.Length > MaxMetadata) throw new Rejected(TooLarge);
                    pos = CheckData(file, pos, end, (int)start, entry, scratch, token);
                    if (directory) continue;
                    if (name.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase)) throw new Rejected(Macros);
                    entries.Add(name, entry);
                }
                if (pos != end || !entries.ContainsKey(Main) || !entries.ContainsKey(Manifest) || !entries.ContainsKey(Root))
                    throw new Rejected(Missing);
                CheckTypes(entries, token);
                var links = new HashSet<string>(StringComparer.Ordinal);
                foreach (var pair in entries)
                    if (pair.Key.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                        CheckRelationships(pair.Key, pair.Value, entries, links, token);
                return links;
            }

            private static uint[] BuildTable()
            {
                var table = new uint[256];
                for (uint i = 0; i < table.Length; i++)
                {
                    uint n = i;
                    for (int bit = 0; bit < 8; bit++) n = (n >> 1) ^ ((n & 1) == 0 ? 0u : 0xedb88320u);
                    table[i] = n;
                }
                return table;
            }

            private static int CheckData(byte[] file, int pos, int end, int start, ZipArchiveEntry entry,
                byte[] buffer, CancellationToken token)
            {
                if (pos > end - 46 || BitConverter.ToUInt32(file, pos) != 0x02014b50) throw new Rejected(Broken);
                int nameLength = BitConverter.ToUInt16(file, pos + 28);
                int next = pos + 46 + nameLength + BitConverter.ToUInt16(file, pos + 30) + BitConverter.ToUInt16(file, pos + 32);
                int local = BitConverter.ToInt32(file, pos + 42);
                if (next > end || nameLength == 0 || nameLength > 4096 || local < 0 || local > start - 30 ||
                    BitConverter.ToUInt32(file, local) != 0x04034b50 ||
                    BitConverter.ToUInt16(file, local + 26) != nameLength ||
                    (file[pos + 8] & 1) != 0 || BitConverter.ToUInt16(file, local + 8) != BitConverter.ToUInt16(file, pos + 10) ||
                    BitConverter.ToUInt32(file, pos + 20) != entry.CompressedLength ||
                    BitConverter.ToUInt32(file, pos + 24) != entry.Length ||
                    local + 30L + nameLength + BitConverter.ToUInt16(file, local + 28) + entry.CompressedLength > start)
                    throw new Rejected(Broken);
                for (int i = 0; i < nameLength; i++)
                    if (file[local + 30 + i] != file[pos + 46 + i]) throw new Rejected(Broken);
                uint expected = BitConverter.ToUInt32(file, pos + 16);
                if ((file[local + 6] & 8) == 0 && BitConverter.ToUInt32(file, local + 14) != expected)
                    throw new Rejected(Broken);
                uint crc = uint.MaxValue;
                long length = 0;
                using (var data = entry.Open())
                {
                    int count;
                    while ((count = data.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        token.ThrowIfCancellationRequested();
                        if ((length += count) > entry.Length) throw new Rejected(Broken);
                        for (int i = 0; i < count; i++) crc = CrcTable[(byte)(crc ^ buffer[i])] ^ (crc >> 8);
                    }
                }
                if (length != entry.Length || ~crc != expected) throw new Rejected(Broken);
                return next;
            }

            private static string Part(string name)
            {
                if (string.IsNullOrEmpty(name) || name.Length > 2048 || name.Contains("//") ||
                    name.StartsWith("/", StringComparison.Ordinal) || name.EndsWith("/", StringComparison.Ordinal))
                    throw new Rejected(InvalidWord);
                var segments = name.Split('/');
                for (int i = 0; i < segments.Length; i++)
                {
                    string value = Uri.UnescapeDataString(segments[i]);
                    if (value == "." || value == ".." || value.IndexOfAny(new[] { '\\', '/', ':', '\0', '?', '#' }) >= 0)
                        throw new Rejected(InvalidWord);
                    segments[i] = value;
                }
                return string.Join("/", segments);
            }

            private static string Resolve(string source, string target)
            {
                int suffix = target.IndexOf('#');
                if (suffix >= 0) target = target.Substring(0, suffix);
                if (target.Length == 0) return source;
                if (target.Length > 2048) throw new Rejected(TooLarge);
                string folder = source.Substring(0, source.LastIndexOf('/') + 1);
                if (target[0] == '/') { target = target.Substring(1); folder = ""; }
                var parts = new List<string>();
                foreach (string segment in target.Split('/'))
                {
                    if (segment == ".") continue;
                    if (segment == "..")
                    {
                        if (parts.Count > 0) parts.RemoveAt(parts.Count - 1);
                        else if (folder.Length != 0) folder = folder.Substring(0, folder.LastIndexOf('/', folder.Length - 2) + 1);
                        else throw new Rejected(InvalidWord);
                    }
                    else parts.Add(Part(segment));
                }
                return folder + string.Join("/", parts);
            }

            private static void Metadata(ZipArchiveEntry entry, string element, string suffix,
                CancellationToken token, Action<XmlReader> inspect)
            {
                if (entry.Length > MaxMetadata) throw new Rejected(TooLarge);
                var settings = new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit,
                    MaxCharactersInDocument = MaxMetadata, IgnoreComments = true, IgnoreProcessingInstructions = true };
                using (var data = entry.Open())
                using (var xml = XmlReader.Create(data, settings))
                {
                    xml.MoveToContent();
                    string ns = xml.NamespaceURI;
                    if (xml.LocalName != element || ns != PackageNs + suffix && ns != StrictNs + suffix)
                        throw new Rejected(InvalidWord);
                    while (xml.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (xml.NodeType == XmlNodeType.Text || xml.NodeType == XmlNodeType.CDATA) throw new Rejected(InvalidWord);
                        if (xml.NodeType != XmlNodeType.Element) continue;
                        if (xml.Depth != 1 || xml.NamespaceURI != ns) throw new Rejected(InvalidWord);
                        inspect(xml);
                    }
                }
            }

            private static string Required(XmlReader reader, string key)
            {
                string value = reader.GetAttribute(key);
                if (string.IsNullOrWhiteSpace(value)) throw new Rejected(InvalidWord);
                return value;
            }

            private static void CheckTypes(Dictionary<string, ZipArchiveEntry> entries, CancellationToken token)
            {
                var types = new Dictionary<string, string>(Names);
                var defaults = new Dictionary<string, string>(Names);
                Metadata(entries[Manifest], "Types", "content-types", token, xml =>
                {
                    string mime = Required(xml, "ContentType");
                    if (xml.LocalName == "Default")
                    {
                        string extension = Required(xml, "Extension");
                        if (defaults.ContainsKey(extension)) throw new Rejected(InvalidWord);
                        defaults.Add(extension, mime);
                    }
                    else if (xml.LocalName == "Override")
                    {
                        string path = Required(xml, "PartName");
                        if (!path.StartsWith("/", StringComparison.Ordinal)) throw new Rejected(InvalidWord);
                        string name = Part(path.Substring(1));
                        if (types.ContainsKey(name)) throw new Rejected(InvalidWord);
                        types.Add(name, mime);
                    }
                    else throw new Rejected(InvalidWord);
                });
                // Word can leave overrides for deleted parts. Only present parts require a matching type.
                foreach (string name in entries.Keys)
                {
                    if (Names.Equals(name, Manifest)) continue;
                    if (!types.TryGetValue(name, out string mime) &&
                        !defaults.TryGetValue(name.Substring(name.LastIndexOf('.') + 1), out mime)) throw new Rejected(Missing);
                    if (mime.IndexOf("vbaProject", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        mime.IndexOf("macroEnabled", StringComparison.OrdinalIgnoreCase) >= 0) throw new Rejected(Macros);
                    if (Names.Equals(name, Main) && !Names.Equals(mime, DocumentType) ||
                        name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && !Names.Equals(mime, RelType))
                        throw new Rejected(InvalidWord);
                }
            }

            private static void CheckRelationships(string path, ZipArchiveEntry entry, Dictionary<string, ZipArchiveEntry> entries,
                HashSet<string> links, CancellationToken token)
            {
                bool root = Names.Equals(path, Root), found = false;
                string source = "";
                if (!root)
                {
                    int index = path.LastIndexOf('/');
                    string owner = path.Substring(index + 1, path.Length - index - 6);
                    string folder = path.Substring(0, index + 1);
                    if (!Names.Equals(folder, "_rels/") && !folder.EndsWith("/_rels/", StringComparison.OrdinalIgnoreCase))
                        throw new Rejected(InvalidWord);
                    source = folder.Substring(0, folder.Length - 6) + owner;
                    if (!entries.ContainsKey(source)) throw new Rejected(Missing);
                }
                var ids = Names.Equals(source, Main) ? links : new HashSet<string>(StringComparer.Ordinal);
                Metadata(entry, "Relationships", "relationships", token, xml =>
                {
                    if (xml.LocalName != "Relationship" || !ids.Add(Required(xml, "Id"))) throw new Rejected(InvalidWord);
                    string type = Required(xml, "Type"), target = Required(xml, "Target");
                    string mode = xml.GetAttribute("TargetMode") ?? "Internal";
                    if (type.EndsWith("/vbaProject", StringComparison.OrdinalIgnoreCase)) throw new Rejected(Macros);
                    bool office = type == Office + "/officeDocument" || type == StrictOffice + "/officeDocument";
                    if (mode == "External" && !office) return;
                    if (mode != "Internal") throw new Rejected(InvalidWord);
                    string part = Resolve(source, target);
                    if (!entries.TryGetValue(part, out var targetEntry) ||
                        targetEntry.Length == 0 && (type.EndsWith("/image", StringComparison.Ordinal) ||
                        type.EndsWith("/audio", StringComparison.Ordinal) || type.EndsWith("/video", StringComparison.Ordinal)))
                        throw new Rejected(Missing);
                    if (!office) return;
                    if (!root || found || !Names.Equals(part, Main)) throw new Rejected(InvalidWord);
                    found = true;
                });
                if (root && !found) throw new Rejected(InvalidWord);
            }

            internal static void CheckLinks(XmlReader xml, HashSet<string> links)
            {
                if (xml.NodeType != XmlNodeType.Element || !xml.HasAttributes) return;
                while (xml.MoveToNextAttribute())
                    if ((xml.NamespaceURI == Office || xml.NamespaceURI == StrictOffice) &&
                        (xml.LocalName == "id" || xml.LocalName == "embed" || xml.LocalName == "link") &&
                        xml.Value.Length != 0 && !links.Contains(xml.Value)) throw new Rejected(Missing);
                xml.MoveToElement();
            }
        }

        // Ruby text can contain a run inside an outer run. Preserve the outer state
        // while projecting the base characters without duplicating phonetic guides.
        private struct ParentRun
        {
            internal int Depth;
            internal bool Language, Visible;
        }

        private static bool Graphic(string name) =>
            name == "drawing" || name == "pict" || name == "txbxContent" || name == "object";

        private static bool HasLanguage(XmlReader reader, string ns) =>
            !string.IsNullOrWhiteSpace(reader.GetAttribute("val", ns)) ||
            !string.IsNullOrWhiteSpace(reader.GetAttribute("eastAsia", ns)) ||
            !string.IsNullOrWhiteSpace(reader.GetAttribute("bidi", ns));

        // One bounded pass. Count explicit XML signals only, never inherited styles, inferred
        // languages or an alternative branch the local reader cannot reliably select.
        private static string Story(XmlReader reader, CancellationToken token, bool version, HashSet<string> links,
            out DocumentEvidence evidence, HeaderFooterPrivacy.SectionLinks sections)
        {
            var text = new StringBuilder();
            // A field without a stored result must not silently erase a citation.
            // Track actual nonempty text runs, not structural tabs or paragraph breaks.
            var fields = new Stack<int>();
            var simpleFields = new Stack<KeyValuePair<int, int>>();
            int resultRuns = 0;
            int hidden = 0, skipDepth = -1, paragraph = -1, value = -1, body = -1;
            bool hasBody = false, hiddenRun = false;
            int run = -1, runProperties = -1, paragraphProperties = -1;
            Stack<ParentRun> parentRuns = null;
            int alternate = -1, pendingRevision = -1, tableDepth = 0;
            int paragraphs = 0, tables = 0, tableParagraphs = 0, captions = 0;
            int languageRuns = 0, hiddenRuns = 0, revisions = 0;
            bool caption = false, explicitLanguage = false, visibleRun = false, partial = false;
            string ns = null;
            while (reader.Read())
            {
                token.ThrowIfCancellationRequested();
                if (reader.Depth > 128 || text.Length > MaxText) throw new Rejected(TooLarge);
                if (version) VersionPackage.CheckLinks(reader, links);
                else sections?.Observe(reader);
                if (pendingRevision >= 0)
                {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == pendingRevision)
                        throw new Rejected(Revisions);
                    if (reader.NodeType == XmlNodeType.Element) pendingRevision = -1;
                }
                if (skipDepth >= 0)
                {
                    if (reader.Depth == skipDepth && reader.NodeType == XmlNodeType.EndElement) skipDepth = -1;
                    continue;
                }
                if (alternate >= 0)
                {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == alternate) alternate = -1;
                    else if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == ns)
                    {
                        // Graphics and text boxes are outside the main story in every branch.
                        // Never concatenate mutually exclusive Choice/Fallback text.
                        if (Graphic(reader.LocalName))
                        {
                            if (!reader.IsEmptyElement) skipDepth = reader.Depth;
                        }
                        else switch (reader.LocalName)
                        {
                            case "t": case "p": case "tbl": case "tab": case "br": case "cr":
                            case "noBreakHyphen": case "softHyphen": case "fldChar": case "altChunk":
                            case "subDoc": case "vanish": case "specVanish":
                                partial = true;
                                skipDepth = alternate;
                                alternate = -1;
                                break;
                        }
                    }
                    continue;
                }
                if (reader.NodeType == XmlNodeType.EndElement)
                {
                    if (simpleFields.Count != 0 && reader.Depth == simpleFields.Peek().Key)
                    {
                        int firstRun = simpleFields.Pop().Value;
                        if (resultRuns == firstRun) throw new Rejected(Fields);
                    }
                    if (reader.Depth == value) value = -1;
                    if (reader.Depth == runProperties) runProperties = -1;
                    if (reader.Depth == paragraphProperties) paragraphProperties = -1;
                    if (reader.Depth == run)
                    {
                        if (hiddenRun) hiddenRuns++;
                        else if (explicitLanguage && visibleRun) languageRuns++;
                        run = -1;
                        hiddenRun = explicitLanguage = visibleRun = false;
                        if (parentRuns != null && parentRuns.Count > 0)
                        {
                            var parent = parentRuns.Pop();
                            run = parent.Depth;
                            explicitLanguage = parent.Language;
                            visibleRun = parent.Visible;
                        }
                    }
                    if (reader.Depth == paragraph)
                    {
                        if (caption) captions++;
                        text.Append('\r');
                        paragraph = -1;
                        caption = false;
                    }
                    if (reader.LocalName == "tbl" && reader.NamespaceURI == ns && tableDepth > 0) tableDepth--;
                    if (reader.Depth == body) body = -1;
                    continue;
                }
                if (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.Whitespace ||
                    reader.NodeType == XmlNodeType.SignificantWhitespace || reader.NodeType == XmlNodeType.CDATA)
                {
                    if (value >= 0 && !hiddenRun && reader.Depth == value + 1 && !string.IsNullOrWhiteSpace(reader.Value))
                    {
                        resultRuns++;
                        if (hidden == 0 && run >= 0) visibleRun = true;
                    }
                    if (value >= 0 && hidden == 0 && !hiddenRun && reader.Depth == value + 1)
                    {
                        if (reader.Value.Length > MaxText - text.Length) throw new Rejected(TooLarge);
                        text.Append(reader.Value);
                    }
                    continue;
                }
                if (reader.NodeType != XmlNodeType.Element) continue;
                string name = reader.LocalName;
                if (reader.Depth == 0)
                {
                    ns = reader.NamespaceURI;
                    if (name != "document" || ns != W && ns != Strict) throw new Rejected(InvalidWord);
                    continue;
                }
                if (name == "AlternateContent" || Graphic(name))
                {
                    if (!reader.IsEmptyElement)
                    {
                        if (name == "AlternateContent" && !version && body >= 0) alternate = reader.Depth;
                        else skipDepth = reader.Depth;
                    }
                    continue;
                }
                if (reader.NamespaceURI != ns) continue;
                if (name == "body" && reader.Depth == 1)
                {
                    if (hasBody || reader.IsEmptyElement) throw new Rejected(InvalidWord);
                    body = reader.Depth;
                    hasBody = true;
                    continue;
                }
                if (body < 0) continue;
                switch (name)
                {
                    case "del": case "ins": case "moveFrom": case "moveTo":
                        // Final-view text is safe to project only for revision wrappers around
                        // paragraph content. Paragraph marks, table rows and empty markers
                        // require the host to resolve the actual paragraph boundaries.
                        if (!version)
                        {
                            if (reader.IsEmptyElement || paragraph < 0 || paragraphProperties >= 0 || run >= 0)
                                throw new Rejected(Revisions);
                            pendingRevision = reader.Depth;
                        }
                        revisions++;
                        if ((name == "del" || name == "moveFrom") && !reader.IsEmptyElement) skipDepth = reader.Depth;
                        break;
                    case "cellIns": case "cellDel": case "cellMerge":
                        if (!version) throw new Rejected(Revisions);
                        break;
                    case "rPrChange": case "pPrChange": case "sectPrChange": case "tblPrChange":
                    case "trPrChange": case "tcPrChange": case "tblGridChange": case "numberingChange":
                        // Old formatting can contain historical language, caption and vanish flags.
                        revisions++;
                        if (!reader.IsEmptyElement) skipDepth = reader.Depth;
                        break;
                    case "altChunk": case "subDoc":
                        throw new Rejected("主文档引用了未展开的内容，请核对合并后的文件。");
                    case "rt":
                        if (!reader.IsEmptyElement) skipDepth = reader.Depth;
                        break;
                    case "r":
                        if (reader.IsEmptyElement) break;
                        if (run >= 0)
                        {
                            if (hiddenRun) { skipDepth = reader.Depth; break; }
                            if (parentRuns == null) parentRuns = new Stack<ParentRun>();
                            parentRuns.Push(new ParentRun { Depth = run, Language = explicitLanguage, Visible = visibleRun });
                        }
                        run = reader.Depth;
                        explicitLanguage = visibleRun = false;
                        break;
                    case "rPr":
                        if (run >= 0 && reader.Depth == run + 1 && !reader.IsEmptyElement) runProperties = reader.Depth;
                        break;
                    case "vanish": case "specVanish":
                        if (run < 0) break;
                        string flag = reader.GetAttribute("val", ns);
                        if (flag != "0" && flag != "off" && flag != "false") hiddenRun = true;
                        break;
                    case "lang":
                        if (runProperties >= 0 && reader.Depth == runProperties + 1 && HasLanguage(reader, ns))
                            explicitLanguage = true;
                        break;
                    case "tbl":
                        tables++;
                        if (!reader.IsEmptyElement) tableDepth++;
                        break;
                    case "p":
                        if (paragraph >= 0) throw new Rejected(InvalidWord);
                        paragraphs++;
                        if (tableDepth != 0) tableParagraphs++;
                        if (!reader.IsEmptyElement) paragraph = reader.Depth;
                        else text.Append('\r');
                        break;
                    case "pPr":
                        if (paragraph >= 0 && reader.Depth == paragraph + 1 && !reader.IsEmptyElement)
                            paragraphProperties = reader.Depth;
                        break;
                    case "pStyle":
                        if (paragraphProperties >= 0 && reader.Depth == paragraphProperties + 1)
                        {
                            string style = reader.GetAttribute("val", ns);
                            if (string.Equals(style, "Caption", StringComparison.OrdinalIgnoreCase) || style == "题注")
                                caption = true;
                        }
                        break;
                    case "t":
                        if (paragraph >= 0 && !reader.IsEmptyElement) value = reader.Depth;
                        break;
                    case "fldSimple":
                        if (reader.IsEmptyElement) throw new Rejected(Fields);
                        simpleFields.Push(new KeyValuePair<int, int>(reader.Depth, resultRuns));
                        break;
                    case "instrText":
                        if (fields.Count == 0 || fields.Peek() >= 0) throw new Rejected(Fields);
                        break;
                    case "fldChar":
                        string kind = reader.GetAttribute("fldCharType", ns);
                        if (kind == "begin" && fields.Count < 64) { fields.Push(-1); hidden++; }
                        else if (kind == "separate" && fields.Count > 0 && fields.Peek() < 0)
                        { fields.Pop(); fields.Push(resultRuns); hidden--; }
                        else if (kind == "end" && fields.Count > 0)
                        {
                            int start = fields.Pop();
                            if (start < 0 || resultRuns == start) throw new Rejected(Fields);
                        }
                        else throw new Rejected(Fields);
                        break;
                    case "tab": case "br": case "cr": case "noBreakHyphen": case "softHyphen":
                        // A tab stop in pPr/tabs is layout metadata, not a character.
                        if (paragraph >= 0 && run >= 0 && reader.Depth == run + 1 && hidden == 0 && !hiddenRun)
                            text.Append(name == "tab" ? '\t' : name == "noBreakHyphen" ? '\u2011' :
                                name == "softHyphen" ? '\u00ad' : '\v');
                        break;
                }
            }
            if (!hasBody) throw new Rejected(InvalidWord);
            if (fields.Count != 0 || simpleFields.Count != 0) throw new Rejected(Fields);
            if (text.Length > MaxText) throw new Rejected(TooLarge);
            evidence = partial
                ? new DocumentEvidence("DOCX", null, null, null, null, null, null, null, true)
                : new DocumentEvidence("DOCX", paragraphs, tables, tableParagraphs, captions, languageRuns, hiddenRuns, revisions);
            return text.ToString();
        }
    }
}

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
    public static partial class PackageReader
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
    }
}

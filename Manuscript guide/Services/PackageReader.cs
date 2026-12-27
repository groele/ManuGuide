using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Security;
using System.Text;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    // The reader never resolves a document relationship, launches Word, or opens
    // a sibling file. The public error surface must not expose system paths.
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

        private sealed class Rejected : Exception
        {
            internal Rejected(string message) : base(message) { }
        }

        internal sealed class Snapshot
        {
            internal readonly string Path;
            internal readonly string Text;
            private readonly long size;
            private readonly DateTime stamp;

            internal Snapshot(string path, string text, long size, DateTime stamp)
            {
                Path = path;
                Text = text;
                this.size = size;
                this.stamp = stamp;
            }

            internal bool StillCurrent()
            {
                try
                {
                    EnsureLocal(Path);
                    var f = new FileInfo(Path);
                    return f.Length == size && f.LastWriteTimeUtc == stamp;
                }
                catch (Exception error) when (ReadFailure(error)) { return false; }
            }
        }

        public static string ReadText(string path, CancellationToken token) => Read(path, token).Text;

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

        internal static Snapshot Read(string path, CancellationToken token)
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
                using (var stream = new FileStream(full, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                {
                    if (length != stream.Length) throw new Rejected(Changed);
                    text = txt ? ReadUtf8(stream, token) : ReadWord(stream, token);
                }
                token.ThrowIfCancellationRequested();
                if (string.IsNullOrWhiteSpace(text)) throw new Rejected("未读取到可核对的主文档文字。");
                if (text.IndexOfAny(new[] { '\u0013', '\u0014', '\u0015', '\0' }) >= 0 ||
                    text.IndexOf("CSL_CITATION", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("CSL_BIBLIOGRAPHY", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("ADDIN EN.", StringComparison.OrdinalIgnoreCase) >= 0)
                    throw new Rejected(Fields);
                var snapshot = new Snapshot(full, text, length, stamp);
                if (!snapshot.StillCurrent()) throw new Rejected(Changed);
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
            error is SecurityException || error is NotSupportedException || error is Rejected;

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
                using (var stream = new MemoryStream(source, false))
                    return ReadWord(stream, token, true, validateOnly);
            }
            catch (Rejected e) { throw new InvalidOperationException(e.Message); }
            catch (Exception e) when (ReadFailure(e) || e is InvalidDataException || e is XmlException)
            { throw new InvalidOperationException(InvalidWord); }
        }

        private static string ReadWord(Stream stream, CancellationToken token, bool version = false, bool validateOnly = false)
        {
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
                ZipArchiveEntry body = null;
                foreach (var entry in zip.Entries)
                {
                    token.ThrowIfCancellationRequested();
                    if (version && entry.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase))
                        throw new Rejected("版本管理仅支持无宏的 DOCX 稿件。");
                    if (!string.Equals(entry.FullName, "word/document.xml", StringComparison.OrdinalIgnoreCase)) continue;
                    if (body != null) throw new Rejected(InvalidWord);
                    body = entry;
                }
                if (body == null) throw new Rejected(InvalidWord);
                if (body.Length > MaxXml) throw new Rejected(TooLarge);
                var options = new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit,
                    MaxCharactersInDocument = MaxXml, IgnoreProcessingInstructions = true, IgnoreComments = true };
                using (var data = body.Open())
                using (var reader = XmlReader.Create(data, options))
                {
                    if (!validateOnly) return Story(reader, token, version);
                    reader.MoveToContent();
                    if (reader.LocalName != "document" || reader.NamespaceURI != W && reader.NamespaceURI != Strict)
                        throw new Rejected(InvalidWord);
                    string ns = reader.NamespaceURI;
                    bool bodySeen = false;
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.Depth > 128) throw new Rejected(TooLarge);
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

        private static string Story(XmlReader reader, CancellationToken token, bool version)
        {
            var text = new StringBuilder();
            // A field without a stored result must not silently erase a citation.
            // Track actual nonempty text runs, not structural tabs or paragraph breaks.
            var fields = new Stack<int>();
            var simpleFields = new Stack<KeyValuePair<int, int>>();
            int resultRuns = 0;
            int hidden = 0, skipDepth = -1, paragraph = -1, value = -1, body = -1;
            bool hasBody = false, hiddenRun = false;
            int run = -1;
            string ns = null;
            while (reader.Read())
            {
                token.ThrowIfCancellationRequested();
                if (reader.Depth > 128 || text.Length > MaxText) throw new Rejected(TooLarge);
                if (skipDepth >= 0)
                {
                    if (reader.Depth == skipDepth && reader.NodeType == XmlNodeType.EndElement) skipDepth = -1;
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
                    if (reader.Depth == run) { run = -1; hiddenRun = false; }
                    if (reader.Depth == paragraph) { text.Append('\r'); paragraph = -1; }
                    if (reader.Depth == body) body = -1;
                    continue;
                }
                if (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.Whitespace ||
                    reader.NodeType == XmlNodeType.SignificantWhitespace || reader.NodeType == XmlNodeType.CDATA)
                {
                    if (value >= 0 && !hiddenRun && reader.Depth == value + 1 && !string.IsNullOrWhiteSpace(reader.Value))
                        resultRuns++;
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
                if (name == "AlternateContent" || name == "drawing" || name == "pict" ||
                    name == "txbxContent" || name == "object")
                {
                    if (!reader.IsEmptyElement) skipDepth = reader.Depth;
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
                        if (version)
                        {
                            if ((name == "del" || name == "moveFrom") && !reader.IsEmptyElement) skipDepth = reader.Depth;
                            break;
                        }
                        throw new Rejected("主文档含未决修订，无法确认可见版本。请使用已核定的副本。");
                    case "altChunk": case "subDoc":
                        throw new Rejected("主文档引用了未展开的内容，请核对合并后的文件。");
                    case "r":
                        if (!reader.IsEmptyElement) { run = reader.Depth; hiddenRun = false; }
                        break;
                    case "vanish": case "specVanish":
                        string flag = reader.GetAttribute("val", ns);
                        if (run >= 0 && flag != "0" && flag != "off" && flag != "false") hiddenRun = true;
                        break;
                    case "p":
                        if (paragraph >= 0) throw new Rejected(InvalidWord);
                        if (!reader.IsEmptyElement) paragraph = reader.Depth;
                        else if (version) text.Append('\r');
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
                    case "tab": case "br": case "cr":
                        if (paragraph >= 0 && hidden == 0 && !hiddenRun) text.Append(name == "tab" ? '\t' : '\v');
                        break;
                }
            }
            if (!hasBody) throw new Rejected(InvalidWord);
            if (fields.Count != 0 || simpleFields.Count != 0) throw new Rejected(Fields);
            if (text.Length > MaxText) throw new Rejected(TooLarge);
            return text.ToString();
        }
    }
}

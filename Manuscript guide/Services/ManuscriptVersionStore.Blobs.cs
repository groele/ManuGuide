using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    internal sealed partial class ManuscriptVersionStore
    {
        private string Blob(string commit, CancellationToken token)
        {
            string row = Run("ls-tree " + Id(commit), token);
            var match = Regex.Match(row, @"\A100644 blob ([a-f0-9]{40})\tmanuscript\.docx\z");
            if (!match.Success) throw new InvalidOperationException("不是受支持的 ManuGuide 单稿件版本。");
            return Id(match.Groups[1].Value);
        }

        private byte[] ReadCommit(string commit, CancellationToken token, bool local = true)
        {
            Id(commit);
            token.ThrowIfCancellationRequested();
            if (!Directory.Exists(Repository)) throw Changed();
            EnsureRepository(token);
            if (local) Run("merge-base --is-ancestor " + commit + " " + Main, token);
            string blob = Blob(commit, token);
            return ReadBlobs(new[] { blob }, false, token);
        }

        internal bool HasCommit(string id, CancellationToken token)
        {
            string result = Run("cat-file --batch-check=%(objecttype)", token, Utf8.GetBytes(Id(id) + "\n"));
            if (result == "commit") return true;
            if (result == id + " missing") return false;
            throw new InvalidOperationException("云端分支未指向稿件提交。");
        }

        internal void ValidateBlobs(IEnumerable<string> blobIds, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var unique = new HashSet<string>(StringComparer.Ordinal);
            var ids = new List<string>();
            foreach (string id in blobIds)
            {
                token.ThrowIfCancellationRequested();
                if (!unique.Add(Id(id))) continue;
                // More than the number of entries that fit the incoming 8 MiB raw log.
                if (ids.Count >= 65536) throw new InvalidOperationException("版本过多，请分段同步。");
                ids.Add(id);
            }
            if (ids.Count != 0) ReadBlobs(ids, true, token);
        }

        private byte[] ReadBlobs(IReadOnlyList<string> ids, bool validateOnly, CancellationToken token)
        {
            byte[] input = Encoding.ASCII.GetBytes(string.Join("\n", ids) + "\n");
            return Git.ReadBatch(input, (stream, ct) => ReadBlobFrames(stream, ids, validateOnly, ct), token);
        }

        internal static byte[] ReadBlobFrames(Stream stream, IReadOnlyList<string> ids, bool validateOnly,
            CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!validateOnly && ids.Count != 1) throw new InvalidOperationException("请选择一个版本。");
            byte[] result = null;
            foreach (string id in ids)
                result = ReadBlobFrame(stream, id, validateOnly, token);
            token.ThrowIfCancellationRequested();
            if (stream.ReadByte() != -1) throw InvalidBlob();
            return result;
        }

        private static InvalidOperationException InvalidBlob() =>
            new InvalidOperationException("版本文件校验失败，请从可靠的备份恢复。");

        // cat-file --batch emits "<id> <type> <size>\n<payload>\n". Verify the header before allocation.
        // Keep the previous payload out of scope when reading the next document on 32-bit Office.
        private static byte[] ReadBlobFrame(Stream stream, string blob, bool validateOnly, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var line = new byte[64];
            int length = 0, b;
            while ((b = stream.ReadByte()) != '\n')
            {
                if (length == line.Length || b < 32 || b > 126) throw InvalidBlob();
                line[length++] = (byte)b;
            }
            string frame = Encoding.ASCII.GetString(line, 0, length);
            const int prefixLength = 40 + 6;
            if (!frame.StartsWith(blob + " blob ", StringComparison.Ordinal) || frame.Length <= prefixLength ||
                frame[prefixLength] == '0' || !int.TryParse(frame.Substring(prefixLength), NumberStyles.None,
                    CultureInfo.InvariantCulture, out int size) || size <= 0 || size > MaxDocument) throw InvalidBlob();
            var bytes = new byte[size];
            using (var hash = SHA1.Create())
            {
                byte[] header = Encoding.ASCII.GetBytes("blob " + size.ToString(CultureInfo.InvariantCulture) + "\0");
                hash.TransformBlock(header, 0, header.Length, header, 0);
                int read;
                for (int offset = 0; offset < size; offset += read)
                {
                    token.ThrowIfCancellationRequested();
                    read = stream.Read(bytes, offset, Math.Min(size - offset, 65536));
                    if (read == 0) throw InvalidBlob();
                    hash.TransformBlock(bytes, offset, read, bytes, offset);
                }
                hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                if (Hex(hash.Hash) != blob || stream.ReadByte() != '\n') throw InvalidBlob();
            }
            if (!validateOnly) return bytes;
            PackageReader.VersionText(bytes, token, true);
            return null;
        }

        internal ManuscriptComparison CompareDetailed(string beforeId, string afterId, CancellationToken token)
        {
            byte[] old = ReadCommit(beforeId, token);
            byte[] current = afterId == null ? ReadSource(token) : ReadCommit(afterId, token);
            return CompareBytes(old, current, token);
        }

        internal static ManuscriptComparison CompareFiles(string before, string after, CancellationToken token)
        {
            var a = new ManuscriptVersionStore(before);
            var b = new ManuscriptVersionStore(after);
            if (a.source.Equals(b.source, IgnoreCase))
                throw new InvalidOperationException("请选择两份不同的稿件文件。");
            return CompareBytes(a.ReadSource(token), b.ReadSource(token), token);
        }

        internal static ManuscriptComparison CompareBytes(byte[] old, byte[] current, CancellationToken token)
        {
            bool identical = Equal(old, current);
            string a = PackageReader.VersionText(old, token);
            string b = identical ? a : PackageReader.VersionText(current, token);
            var result = ManuscriptVersionDiff.Detailed(a, b, token);
            if (!identical) result.Layout = DocumentFormatComparison.Compare(old, current, result, token);
            if (identical && result.Complete) result.Summary = "两个版本的完整 DOCX 文件相同。";
            else
            {
                result.Summary += "\r\n按接受修订后的文字预览，未改动 Word 中的修订。";
                if (result.Layout.Formats.Count != 0 || result.Layout.Pictures.Count != 0)
                    result.Summary += $"\r\n格式变化 {result.Layout.Formats.Count} 段，图片变化 {result.Layout.Pictures.Count} 处。";
                if (result.Layout.Warning != null) result.Summary += "\r\n" + result.Layout.Warning;
            }
            return result;
        }

        // Build a standalone one-paragraph package. No relationships, styles, revisions,
        // properties or markup from either source document are carried into the excerpt.
        internal static void SaveParagraph(string text, string destination, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(text) || text.IndexOfAny(new[] { '\r', '\n', '\v', '\f', '\u2028', '\u2029' }) >= 0)
                throw new InvalidOperationException("请选择一个含有文字的正文段落。");
            const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string main = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
            const string relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
            using (var stream = new MemoryStream())
            {
                using (var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
                {
                    var part = package.CreatePart(new Uri("/word/document.xml", UriKind.Relative), main, CompressionOption.Normal);
                    package.CreateRelationship(part.Uri, TargetMode.Internal, relationship);
                    using (var output = part.GetStream(FileMode.Create, FileAccess.Write))
                    using (var xml = XmlWriter.Create(output, new XmlWriterSettings { Encoding = Utf8 }))
                    {
                        xml.WriteStartElement("w", "document", w);
                        xml.WriteStartElement("w", "body", w);
                        xml.WriteStartElement("w", "p", w);
                        xml.WriteStartElement("w", "r", w);
                        for (int start = 0; start < text.Length;)
                        {
                            token.ThrowIfCancellationRequested();
                            int end = text.IndexOf('\t', start);
                            if (end < 0) end = text.Length;
                            if (end != start)
                            {
                                xml.WriteStartElement("w", "t", w);
                                xml.WriteAttributeString("xml", "space", null, "preserve");
                                xml.WriteString(text.Substring(start, end - start));
                                xml.WriteEndElement();
                            }
                            if (end < text.Length) xml.WriteElementString("w", "tab", w, "");
                            start = end + 1;
                        }
                        xml.WriteEndDocument();
                    }
                }
                var bytes = stream.ToArray();
                if (PackageReader.VersionText(bytes, token) != text + "\r")
                    throw new InvalidOperationException("段落校验失败，未写入文件。");
                WriteNewCopy(bytes, destination, token, null, DefaultRoot);
            }
        }

        internal void WriteCopy(byte[] bytes, string destination, CancellationToken token) =>
            WriteNewCopy(bytes, destination, token, source, root);

        private static void WriteNewCopy(byte[] bytes, string destination, CancellationToken token, string source, string root)
        {
            string path = LocalPath(destination);
            if (string.Equals(path, source, IgnoreCase) || path.StartsWith(root + "\\", IgnoreCase) || File.Exists(path))
                throw new InvalidOperationException("恢复只能另存为新文件，请换一个文件名。");
            string directory = Path.GetDirectoryName(path);
            Local(directory);
            PackageReader.VersionText(bytes, token, true);
            string temp = Path.Combine(directory, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    output.Write(bytes, 0, bytes.Length);
                    output.Flush(true);
                }
                token.ThrowIfCancellationRequested();
                File.Move(temp, path);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    internal sealed class ManuscriptVersion
    {
        internal string Id { get; }
        internal string Message { get; }
        internal DateTimeOffset Created { get; }
        internal ManuscriptVersion(string id, string message, DateTimeOffset created)
        { Id = id; Message = message; Created = created; }
    }

    // No work tree, index, origin or Word automation. Only a successful compare-and-swap
    // of refs/heads/main publishes a checkpoint to the author's local history.
    internal sealed partial class ManuscriptVersionStore
    {
        internal const int MaxDocument = 64 * 1024 * 1024;
        internal const string Main = "refs/heads/main";
        private const string FileName = "manuscript.docx";
        private static readonly Encoding Utf8 = new UTF8Encoding(false, true);
        private static readonly StringComparison IgnoreCase = StringComparison.OrdinalIgnoreCase;
        private static string DefaultRoot => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ManuscriptGuide", "Versions");
        private readonly string source, root, fingerprint;
        private readonly Lazy<ManuscriptGitProcess> git;
        internal string Repository { get; }
        private ManuscriptGitProcess Git => git.Value;

        internal ManuscriptVersionStore(string path, string root = null)
        {
            source = LocalPath(path);
            this.root = Path.GetFullPath(root ?? DefaultRoot);
            using (var sha = SHA256.Create())
                fingerprint = Hex(sha.ComputeHash(Utf8.GetBytes(source.ToUpperInvariant())));
            // Leave room for objects/pack/pack-<id>.pack on hosts with MAX_PATH.
            Repository = Path.Combine(this.root, fingerprint.Substring(0, 32) + ".git");
            git = new Lazy<ManuscriptGitProcess>(() => new ManuscriptGitProcess(Repository));
        }

        private static string LocalPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || path.Length < 4 || path[1] != ':' ||
                (path[2] != '\\' && path[2] != '/') || path.IndexOf(':', 2) >= 0 ||
                !string.Equals(Path.GetExtension(path), ".docx", IgnoreCase) ||
                Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
                throw new InvalidOperationException("请先将稿件保存为本机 .docx 文件。");
            string full = Path.GetFullPath(path);
            var drive = new DriveInfo(Path.GetPathRoot(full)).DriveType;
            if (drive != DriveType.Fixed && drive != DriveType.Removable)
                throw new InvalidOperationException("请使用本机磁盘上的 DOCX 副本。");
            return full;
        }

        private static string Hex(byte[] b) => BitConverter.ToString(b).Replace("-", "").ToLowerInvariant();
        internal static string Id(string value)
        {
            if (value == null || !Regex.IsMatch(value, @"\A[a-f0-9]{40}\z") || value == new string('0', 40))
                throw new InvalidOperationException("版本标识无效，请刷新历史。");
            return value;
        }

        internal string Run(string args, CancellationToken token, byte[] input = null, int limit = 8192) =>
            Utf8.GetString(Git.Run(args, input, limit, token)).TrimEnd('\r', '\n');

        private static void Local(string path)
        {
            try { PackageReader.ValidateLocal(path); }
            catch (InvalidDataException) { throw new InvalidOperationException("请使用本机可用的文件或目录，排除链接及按需下载文件。"); }
        }

        private void EnsureRepository(CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!Directory.Exists(Repository))
            {
                _ = Git; // Resolve Git before creating any persistent state.
                Directory.CreateDirectory(root);
                Local(root);
                string temp = Path.Combine(root, Guid.NewGuid().ToString("N") + ".init");
                Directory.CreateDirectory(temp);
                try
                {
                    new ManuscriptGitProcess(temp).Run("init --bare --initial-branch=main --object-format=sha1", null, 4096, token);
                    File.WriteAllText(Path.Combine(temp, "manuguide.version"), "1\n" + fingerprint, Utf8);
                    token.ThrowIfCancellationRequested();
                    try { Directory.Move(temp, Repository); }
                    catch (IOException) when (Directory.Exists(Repository)) { }
                }
                finally { if (Directory.Exists(temp)) Directory.Delete(temp, true); }
            }
            Local(Repository);
            string stamp = Path.Combine(Repository, "manuguide.version");
            Local(stamp);
            if (new FileInfo(stamp).Length != 66 || File.ReadAllText(stamp, Utf8) != "1\n" + fingerprint)
                throw new InvalidOperationException("当前版本库格式不兼容，未改动现有历史。");
        }

        internal string Head(CancellationToken token)
        {
            string text = Run("for-each-ref --format=%(objectname) " + Main, token);
            return text.Length == 0 ? null : Id(text);
        }

        internal IReadOnlyList<ManuscriptVersion> History(CancellationToken token) => History(0, token);

        internal IReadOnlyList<ManuscriptVersion> History(int skip, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (skip < 0) throw new ArgumentOutOfRangeException(nameof(skip));
            if (!Directory.Exists(Repository)) return Array.Empty<ManuscriptVersion>();
            EnsureRepository(token);
            string tip = Head(token);
            if (tip == null) return Array.Empty<ManuscriptVersion>();
            return ReadHistory(tip, skip, token);
        }

        private ManuscriptVersion[] ReadHistory(string tip, int skip, CancellationToken token)
        {
            var records = Run("log --first-parent --no-decorate --max-count=200 --skip=" +
                skip.ToString(CultureInfo.InvariantCulture) + " --format=%H%x09%ct%x09%s " + Id(tip), token, limit: 128 * 1024);
            if (records.Length == 0) return Array.Empty<ManuscriptVersion>();
            return records.Split('\n').Select(row =>
            {
                token.ThrowIfCancellationRequested();
                return Parse(row.TrimEnd('\r'));
            }).ToArray();
        }

        // Search metadata at one immutable tip. Resume from the last returned commit
        // instead of repeatedly walking an ever longer prefix of the current branch.
        internal IReadOnlyList<ManuscriptVersion> SearchHistory(string query, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            string[] words = (query ?? "").Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
            if (words.Length == 0 || !Directory.Exists(Repository)) return Array.Empty<ManuscriptVersion>();
            EnsureRepository(token);
            string tip = Head(token), cursor = tip;
            var matches = new List<ManuscriptVersion>();
            for (int skip = 0; cursor != null; skip = 1)
            {
                var batch = ReadHistory(cursor, skip, token);
                foreach (var item in batch)
                {
                    token.ThrowIfCancellationRequested();
                    string date = item.Created.ToLocalTime().ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);
                    if (words.All(word => item.Message.IndexOf(word, IgnoreCase) >= 0 ||
                        item.Id.StartsWith(word, IgnoreCase) || date.IndexOf(word, IgnoreCase) >= 0))
                        matches.Add(item);
                }
                cursor = batch.Length == 200 ? batch[batch.Length - 1].Id : null;
            }
            token.ThrowIfCancellationRequested();
            if (Head(token) != tip) throw Changed();
            return matches;
        }

        private static ManuscriptVersion Parse(string row)
        {
            var parts = row.Split('\t');
            if (parts.Length != 3 || !long.TryParse(parts[1], NumberStyles.None, CultureInfo.InvariantCulture, out long time) ||
                time > 253402300799L) throw new InvalidOperationException("版本记录无法解析。");
            return new ManuscriptVersion(Id(parts[0]), Note(parts[2]), DateTimeOffset.FromUnixTimeSeconds(time));
        }

        private static string Note(string input)
        {
            string value = (input ?? "").Trim();
            if (value.Length == 0 || value.Length > 120 || value.Any(char.IsControl) ||
                value.IndexOfAny(new[] { '\u2028', '\u2029' }) >= 0)
                throw new InvalidOperationException("请输入 1 至 120 个字符的单行版本说明。");
            return value;
        }

        internal byte[] ReadSource(CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            Local(source);
            var before = new FileInfo(source);
            DateTime stamp = before.LastWriteTimeUtc;
            byte[] bytes;
            using (var stream = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                if (stream.Length == 0 || stream.Length > MaxDocument)
                    throw new InvalidOperationException("请选择非空且不超过 64 MiB 的 DOCX 稿件。");
                bytes = new byte[stream.Length];
                int n;
                for (int pos = 0; pos < bytes.Length; pos += n)
                {
                    token.ThrowIfCancellationRequested();
                    n = stream.Read(bytes, pos, Math.Min(65536, bytes.Length - pos));
                    if (n == 0) throw Changed();
                }
            }
            var after = new FileInfo(source);
            if (after.LastWriteTimeUtc != stamp || after.Length != bytes.Length) throw Changed();
            return bytes;
        }

        private static InvalidOperationException Changed() =>
            new InvalidOperationException("稿件或历史已经变化，请先保存文档并刷新版本列表。");

        internal ManuscriptVersion Commit(string message, CancellationToken token)
        {
            string note = Note(message);
            byte[] bytes = ReadSource(token);
            PackageReader.VersionText(bytes, token, true);
            EnsureRepository(token);
            string previous = Head(token);
            string blob = Id(Run("hash-object --stdin -w", token, bytes));
            if (previous != null && Blob(previous, token) == blob)
                throw new InvalidOperationException("与最新节点完全相同，无需重复保存。");
            string tree = Id(Run("mktree", token, Utf8.GetBytes("100644 blob " + blob + "\t" + FileName + "\n")));
            string commit = Id(Run("commit-tree " + tree + (previous == null ? "" : " -p " + previous),
                token, Utf8.GetBytes(note + "\n")));
            var record = Describe(commit, token);
            // Word saves by renaming files. Reopen by name, including on equal-length edits.
            if (!Equal(bytes, ReadSource(token))) throw Changed();
            Advance(previous, commit, token);
            return record;
        }

        private static bool Equal(byte[] x, byte[] y)
        {
            if (x.Length != y.Length) return false;
            for (int i = 0; i < x.Length; i++) if (x[i] != y[i]) return false;
            return true;
        }

        internal ManuscriptVersion Describe(string commit, CancellationToken token) =>
            Parse(Run("log -1 --no-decorate --format=%H%x09%ct%x09%s " + Id(commit), token));

        private void Advance(string previous, string commit, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            Run("update-ref --no-deref " + Main + " " + Id(commit) + " " +
                (previous == null ? new string('0', 40) : Id(previous)), CancellationToken.None);
        }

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

        internal string Compare(string beforeId, string afterId, CancellationToken token) =>
            CompareDetailed(beforeId, afterId, token).Summary;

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

        internal void Restore(string id, string destination, CancellationToken token) =>
            WriteCopy(ReadCommit(id, token), destination, token);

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

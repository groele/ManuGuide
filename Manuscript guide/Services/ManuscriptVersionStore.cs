using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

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
        private readonly string source, root, fingerprint;
        private readonly Lazy<ManuscriptGitProcess> git;
        internal string Repository { get; }
        private ManuscriptGitProcess Git => git.Value;

        internal ManuscriptVersionStore(string path, string root = null)
        {
            source = LocalPath(path);
            this.root = Path.GetFullPath(root ?? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ManuscriptGuide", "Versions"));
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
            var records = Run("log --first-parent --no-decorate --max-count=200 --skip=" +
                skip.ToString(CultureInfo.InvariantCulture) + " --format=%H%x09%ct%x09%s " + tip, token, limit: 128 * 1024);
            return records.Length == 0 ? Array.Empty<ManuscriptVersion>() :
                records.Split('\n').Select(row => Parse(row.TrimEnd('\r'))).ToArray();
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

        private byte[] ReadSource(CancellationToken token)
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
            byte[] bytes = Git.Run("cat-file blob " + blob, null, MaxDocument, token);
            // Verify Git's blob framing as well as the payload before exposing any copy.
            using (var hash = SHA1.Create())
            {
                byte[] header = Encoding.ASCII.GetBytes("blob " + bytes.Length.ToString(CultureInfo.InvariantCulture) + "\0");
                hash.TransformBlock(header, 0, header.Length, header, 0);
                hash.TransformBlock(bytes, 0, bytes.Length, bytes, 0);
                hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                if (Hex(hash.Hash) != blob) throw new InvalidOperationException("版本文件校验失败，请从可靠的备份恢复。");
            }
            return bytes;
        }

        internal string Compare(string beforeId, string afterId, CancellationToken token)
        {
            byte[] old = ReadCommit(beforeId, token);
            byte[] current = afterId == null ? ReadSource(token) : ReadCommit(afterId, token);
            if (Equal(old, current)) return "两个版本的完整 DOCX 文件相同。";
            string a = PackageReader.VersionText(old, token), b = PackageReader.VersionText(current, token);
            return ManuscriptVersionDiff.Compare(a, b, token) + "\r\n按接受修订后的文字预览，未改动 Word 中的修订。";
        }

        internal void Restore(string id, string destination, CancellationToken token) =>
            WriteCopy(ReadCommit(id, token), destination, token);

        private void WriteCopy(byte[] bytes, string destination, CancellationToken token)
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

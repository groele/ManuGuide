using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // Share the schedule across views of the same document. A Save As starts a
    // different schedule, and closing the document releases the in-memory state.
    internal sealed class TimedBackupPlan
    {
        private static readonly ConditionalWeakTable<Word.Document, TimedBackupPlan> Plans =
            new ConditionalWeakTable<Word.Document, TimedBackupPlan>();
        internal static readonly int[] Intervals = { 0, 5, 10, 15, 30, 60 };
        private const int Keep = 10;
        internal static readonly Regex Owned = new Regex(
            @"\Amg_\d{8}_\d{6}_\d{7}_[A-F0-9]{24}_[A-F0-9]{24}\.docx\z", RegexOptions.CultureInvariant);
        private readonly string source;
        internal string Folder { get; }
        private string Preference => Path.Combine(Folder, "interval.txt");
        internal int Minutes { get; private set; }
        internal DateTime DueUtc { get; private set; }
        internal string Status { get; private set; }
        internal bool Running { get; private set; }

        internal static TimedBackupPlan ForDocument(Word.Document document)
        {
            if (document == null) return null;
            string path = document.FullName;
            if (Plans.TryGetValue(document, out var plan))
            {
                if (plan.Matches(path)) return plan;
                Plans.Remove(document);
            }
            if (path.Length < 4 || path[1] != ':' || path[2] != '\\' ||
                !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) return null;
            plan = new TimedBackupPlan(path, Path.Combine(DocumentBackupService.RecoveryDirectory, "Timed"), DateTime.UtcNow);
            Plans.Add(document, plan);
            return plan;
        }

        internal TimedBackupPlan(string path, string root, DateTime now)
        {
            source = Path.GetFullPath(path);
            if (!Matches(path) || !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith(@"\\") || source.StartsWith(Path.GetFullPath(root).TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase))
                throw new IOException("请使用本地 DOCX 原稿。");
            Folder = Path.Combine(root, SourceKey(source));
            if (!File.Exists(Preference)) return;
            Minutes = ReadMinutes();
            DueUtc = now.AddMinutes(Minutes);
        }

        internal bool Matches(string path) => string.Equals(source, path, StringComparison.OrdinalIgnoreCase);

        private int ReadMinutes()
        {
            PackageReader.ValidateLocal(Preference);
            if (new FileInfo(Preference).Length > 8 || !int.TryParse(File.ReadAllText(Preference), out int minutes) ||
                !Intervals.Contains(minutes)) throw new IOException("无法读取定时备份间隔。");
            return minutes;
        }

        internal void Configure(int minutes, DateTime now)
        {
            if (!Intervals.Contains(minutes)) throw new ArgumentOutOfRangeException(nameof(minutes));
            if (Running) throw new InvalidOperationException("定时备份正在进行。");
            if (minutes > 0) PackageReader.ValidateLocal(source);
            Directory.CreateDirectory(Folder);
            PackageReader.ValidateLocal(Folder);
            string temp = Path.Combine(Folder, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                File.WriteAllText(temp, minutes.ToString(CultureInfo.InvariantCulture));
                if (File.Exists(Preference)) File.Replace(temp, Preference, null);
                else File.Move(temp, Preference);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
            Minutes = minutes;
            DueUtc = now.AddMinutes(minutes);
            Status = null;
        }

        internal async Task<bool> RunIfDueAsync(IBackupSource document, DateTime now, CancellationToken token)
        {
            if (Running || Minutes == 0 || now < DueUtc) return false;
            Running = true;
            try
            {
                token.ThrowIfCancellationRequested();
                if (!Matches(document.FullName)) return false;
                int current = ReadMinutes();
                if (current != Minutes)
                {
                    Minutes = current;
                    DueUtc = now.AddMinutes(current);
                    Status = null;
                    return false;
                }
                PackageReader.ValidateLocal(source);
                string path = await DocumentBackupService.CreateAsync(document, Folder, token, timed: this);
                DueUtc = now.AddMinutes(Minutes);
                Status = now.ToLocalTime().ToString("HH:mm") + (path == null ? " 内容未变" : " 已备份");
                if (path != null)
                {
                    try { await Task.Run(() => Trim(path, token), token); }
                    catch (Exception ex) when (!(ex is OperationCanceledException))
                    { Status += "，旧副本清理未完成"; }
                }
                return path != null;
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(ex);
                Status = "备份未完成，请检查文档保护、权限和磁盘空间";
                DueUtc = now.AddMinutes(1);
                return false;
            }
            finally { Running = false; }
        }

        // Separate hashes identify unchanged Word exports and later user edits
        // to a published DOCX. Never rotate a renamed, modified or foreign file.
        internal static string Digest(Stream stream)
        {
            using (var sha = SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(stream), 0, 12).Replace("-", "");
        }

        // Word regenerates separator paragraphs and their revision session IDs
        // when exporting footnotes/endnotes. Ignore those IDs only for comparison.
        private static readonly Regex ExportNoise = new Regex(
            @"<w:rsid w:val=""[0-9A-Fa-f]{8}""\s*/>|" +
            @"<w:(?:footnote|endnote) w:type=""(?:separator|continuationSeparator)""[^>]*>\s*<w:p [^>]*>",
            RegexOptions.CultureInvariant);
        private static readonly Regex SessionId = new Regex(@" (?:w14:paraId|w:rsidR(?:Default)?)=""[0-9A-Fa-f]{8}""");

        internal static string SourceKey(string path) =>
            Fingerprint(DocumentBackupService.IsCloudPath(path) ? path : path.ToUpperInvariant());

        private static string Fingerprint(string text, bool snapshot = false)
        {
            using (var sha = SHA256.Create())
            using (var output = new CryptoStream(Stream.Null, sha, CryptoStreamMode.Write))
            {
                using (var writer = new StreamWriter(output, new UTF8Encoding(false), 8192, true))
                {
                    // Stream the unchanged sections without duplicating large base64 images.
                    int position = 0;
                    char[] buffer = new char[8192];
                    void WriteUntil(int end)
                    {
                        while (position < end)
                        {
                            int count = Math.Min(end - position, buffer.Length);
                            text.CopyTo(position, buffer, 0, count);
                            writer.Write(buffer, 0, count);
                            position += count;
                        }
                    }
                    if (snapshot)
                        foreach (Match match in ExportNoise.Matches(text))
                        {
                            WriteUntil(match.Index);
                            if (!match.Value.StartsWith("<w:rsid ", StringComparison.Ordinal))
                                writer.Write(SessionId.Replace(match.Value, ""));
                            position += match.Length;
                        }
                    WriteUntil(text.Length);
                }
                output.FlushFinalBlock();
                return BitConverter.ToString(sha.Hash, 0, 12).Replace("-", "");
            }
        }

        private string[] Copies()
        {
            PackageReader.ValidateLocal(Folder);
            return Directory.GetFiles(Folder, "mg_*.docx")
                .Where(p => Owned.IsMatch(Path.GetFileName(p)))
                .OrderByDescending(p => p, StringComparer.Ordinal).ToArray();
        }

        internal static bool Intact(string path)
        {
            try
            {
                PackageReader.ValidateLocal(path);
                using (var input = File.OpenRead(path))
                    return path.EndsWith("_" + Digest(input) + ".docx", StringComparison.Ordinal);
            }
            catch (Exception ex) when (ex is IOException || ex is InvalidDataException || ex is UnauthorizedAccessException)
            {
                // A locked or missing copy cannot prove that a new snapshot is redundant.
                return false;
            }
        }

        internal string NextFileName(string xml)
        {
            string id = "_" + Fingerprint(xml, true) + "_";
            string latest = Copies().FirstOrDefault();
            if (latest != null && Path.GetFileName(latest).Contains(id) && Intact(latest)) return null;
            return "mg_" + DateTime.UtcNow.ToString("yyyyMMdd_HHmmss_fffffff", CultureInfo.InvariantCulture) + id;
        }

        internal string VerifiedPath(string name, Stream staged)
        {
            staged.Position = 0;
            return Path.Combine(Folder, name + Digest(staged) + ".docx");
        }

        private void Trim(string published, CancellationToken token)
        {
            var files = Copies();
            if (files.Length <= Keep) return;
            int verified = 0;
            string folder = Path.Combine(Folder, "Details");
            foreach (string path in files)
            {
                token.ThrowIfCancellationRequested();
                if (BackupDetails.Load(folder, path).Pinned || !Intact(path)) continue;
                if (++verified <= Keep || path == published) continue;
                token.ThrowIfCancellationRequested();
                using (BackupDetails.Lock(folder))
                {
                    if (BackupDetails.Load(folder, path).Pinned || !Intact(path)) continue;
                    token.ThrowIfCancellationRequested();
                    BackupDetails.Remove(folder, path);
                }
            }
        }
    }
}

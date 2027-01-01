using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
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
    internal sealed partial class TimedBackupPlan
    {
        private static readonly ConditionalWeakTable<Word.Document, TimedBackupPlan> Plans =
            new ConditionalWeakTable<Word.Document, TimedBackupPlan>();

        internal const int Smart = -1;

        internal static readonly int[] Intervals = { 0, Smart, 5, 10, 15, 30, 60 };

        private const int Keep = 10;

        internal static readonly Regex Owned = new Regex(
            @"\Amg_\d{8}_\d{6}_\d{7}_[A-F0-9]{24}_[A-F0-9]{24}\.docx\z", RegexOptions.CultureInvariant);

        private readonly string source;

        private BackupIdentity identity;

        private DateTime cycleStart;

        private int? previousLength;

        private bool? previousSaved;

        private int changes, samples, quietChecks;

        private bool retry;

        internal bool Tiered { get; private set; }

        internal bool Enabled => Minutes != 0;

        internal bool Adaptive => Minutes == Smart;

        internal int EffectiveMinutes { get; private set; }

        internal string OriginalPath => identity.PreviousPath;

        internal BackupFolders Folders => identity.Folders;

        internal string Folder => Folders.Timed;

        private string Preference => Path.Combine(Folder, "interval.txt");

        internal int Minutes { get; private set; }

        internal DateTime DueUtc { get; private set; }

        internal string Status { get; private set; }

        internal bool Running { get; private set; }

        internal static void RefreshAfterSave(Word.Document document)
        {
            if (!Plans.TryGetValue(document, out var plan)) return;
            if (plan.Matches(document.FullName))
            {
                var updated = BackupIdentity.Resolve(plan.source, plan.Folders.Root);
                if (updated.Key == plan.identity.Key && updated.Folders.Generation == plan.Folders.Generation)
                {
                    plan.identity = updated;
                    return; // Ctrl+S must not postpone an upcoming check.
                }
            }
            Plans.Remove(document);
        }

        internal static void ForgetInactive(Word.Document document)
        {
            if (Plans.TryGetValue(document, out var plan) && !plan.Enabled) Plans.Remove(document);
        }

        internal static TimedBackupPlan ForDocument(Word.Document document, string recovery = null)
        {
            if (document == null) return null;
            recovery = Path.GetFullPath(recovery ?? DocumentBackupService.RecoveryDirectory);
            string path = document.FullName;
            if (Plans.TryGetValue(document, out var plan))
            {
                if (plan.Matches(path) && string.Equals(plan.Folders.Root, recovery, StringComparison.OrdinalIgnoreCase))
                    return plan;
                Plans.Remove(document);
            }
            if (path.Length < 4 || path[1] != ':' || path[2] != '\\' ||
                !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) return null;
            plan = new TimedBackupPlan(path, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            Plans.Add(document, plan);
            return plan;
        }

        internal TimedBackupPlan(string path, string root, DateTime now)
        {
            source = Path.GetFullPath(path);
            string recovery = Path.GetDirectoryName(Path.GetFullPath(root));
            if (!Matches(path) || !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith(@"\\") || source.StartsWith(Path.GetFullPath(root).TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase) ||
                source.StartsWith(Path.Combine(recovery, "稿件") + "\\", StringComparison.OrdinalIgnoreCase))
                throw new IOException("请使用本地 DOCX 原稿。");
            identity = BackupIdentity.Resolve(source, recovery);
            Folders.IsAvailable();
            if (!File.Exists(Preference)) return;
            Minutes = ReadMinutes(out bool tiered);
            Tiered = tiered;
            if (Enabled) identity.Remember();
            Restart(now);
        }

        internal bool Matches(string path) => string.Equals(source, path, StringComparison.OrdinalIgnoreCase);

        internal void CheckSource()
        {
            identity.RequireRegistration();
            Folders.RequireOwner();
        }

        private int ReadMinutes(out bool tiered)
        {
            Folders.RequireOwner();
            return ParsePreference(Preference, out tiered);
        }

        internal static string DescribePolicy(BackupFolders folders)
        {
            string file = Path.Combine(folders.Timed, "interval.txt");
            if (!File.Exists(file)) return "定时备份已关闭";
            int minutes = ParsePreference(file, out bool tiered);
            if (minutes == 0) return "定时备份已关闭";
            return (minutes == Smart ? "智能备份" : $"每 {minutes} 分钟") +
                (tiered ? " · 分级保留 30 天" : " · 保留最近 10 份");
        }

        private static int ParsePreference(string file, out bool tiered)
        {
            PackageReader.ValidateLocal(file);
            if (new FileInfo(file).Length > 16) throw new IOException("无法读取备份策略。");
            string value = File.ReadAllText(file).Trim();
            tiered = value.EndsWith(":T", StringComparison.Ordinal);
            if (tiered) value = value.Substring(0, value.Length - 2);
            if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int minutes) ||
                !Intervals.Contains(minutes)) throw new IOException("无法读取定时备份间隔。");
            return minutes;
        }

        internal void Configure(int minutes, DateTime now, bool? tiered = null)
        {
            if (!Intervals.Contains(minutes)) throw new ArgumentOutOfRangeException(nameof(minutes));
            if (Running) throw new InvalidOperationException("定时备份正在进行。");
            PackageReader.ValidateLocal(source);
            identity.CheckCurrent();
            identity.Remember();
            Folders.Prepare(Folder);
            bool tiers = tiered ?? (minutes == Smart || Tiered);
            string temp = Path.Combine(Folder, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                byte[] payload = Encoding.UTF8.GetBytes(minutes.ToString(CultureInfo.InvariantCulture) + (tiers ? ":T" : ""));
                using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    stream.Write(payload, 0, payload.Length);
                    stream.Flush(true);
                }
                if (File.Exists(Preference)) File.Replace(temp, Preference, null);
                else File.Move(temp, Preference);
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
            Minutes = minutes;
            Tiered = tiers;
            Restart(now);
            Status = null;
        }

        private void Restart(DateTime now, bool unchanged = false)
        {
            cycleStart = now;
            retry = false;
            changes = samples = 0;
            quietChecks = unchanged ? Math.Min(2, quietChecks + 1) : 0;
            EffectiveMinutes = Adaptive ? (quietChecks == 2 ? 30 : 10) : Minutes;
            DueUtc = now.AddMinutes(EffectiveMinutes);
        }

        // Only sample two inexpensive Word properties on the STA. A bounded periodic
        // export is still needed for formatting and equal-length replacements.
        internal void Observe(DateTime now, int length, bool saved)
        {
            if (!Adaptive || Running || retry || length < 0) return;
            if (previousLength.HasValue && (previousLength != length || previousSaved != saved))
            {
                changes = (int)Math.Min(1000L, changes + Math.Abs((long)length - previousLength.Value));
                samples++;
                int requested = changes >= 500 || samples >= 4 ? 5 : 10;
                if (requested < EffectiveMinutes)
                {
                    EffectiveMinutes = requested;
                    DueUtc = cycleStart.AddMinutes(requested);
                }
            }
            previousLength = length;
            previousSaved = saved;
        }

        internal async Task<bool> RunIfDueAsync(IBackupSource document, DateTime now, CancellationToken token)
        {
            if (Running || Minutes == 0 || now < DueUtc) return false;
            Running = true;
            try
            {
                token.ThrowIfCancellationRequested();
                if (!Matches(document.FullName)) return false;
                int current = ReadMinutes(out bool tiered);
                if (current != Minutes || tiered != Tiered)
                {
                    Minutes = current;
                    Tiered = tiered;
                    Restart(now);
                    Status = null;
                    return false;
                }
                PackageReader.ValidateLocal(source);
                identity.RequireRegistration();
                Folders.Prepare(Folder);
                string path = await DocumentBackupService.CreateAsync(document, Folder, token, timed: this);
                Restart(now, path == null);
                Status = now.ToLocalTime().ToString("HH:mm") + (path == null ? " 内容未变" : " 已备份");
                if (path != null)
                {
                    try { await Task.Run(() => Trim(path, now, token), token); }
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
                retry = true;
                DueUtc = now.AddMinutes(1);
                return false;
            }
            finally { Running = false; }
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
    }
}

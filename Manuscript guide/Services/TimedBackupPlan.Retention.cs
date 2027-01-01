using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal sealed partial class TimedBackupPlan
    {
        // Separate hashes identify unchanged Word exports and later user edits
        // to a published DOCX. Never rotate a renamed, modified or foreign file.
        internal static string Digest(Stream stream)
        {
            using (var sha = SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(stream), 0, 12).Replace("-", "");
        }

        private string[] Copies()
        {
            Folders.RequireOwner();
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

        internal static bool TryTimestamp(string name, out DateTime utc)
        {
            utc = default(DateTime);
            return Owned.IsMatch(name) && DateTime.TryParseExact(name.Substring(3, 23), "yyyyMMdd_HHmmss_fffffff",
                CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out utc);
        }

        // Age chooses the tier, but buckets are anchored to the UTC clock. A sliding
        // bucket would keep evicting yesterday's survivor as newer copies age in.
        internal static long Bucket(DateTime now, DateTime created)
        {
            var age = now - created;
            if (age < TimeSpan.Zero) return -1;
            if (age < TimeSpan.FromHours(1)) return created.Ticks / (5 * TimeSpan.TicksPerMinute) * 3;
            if (age < TimeSpan.FromDays(1)) return created.Ticks / TimeSpan.TicksPerHour * 3 + 1;
            if (age < TimeSpan.FromDays(30)) return created.Ticks / TimeSpan.TicksPerDay * 3 + 2;
            return -2;
        }

        internal void Trim(string published, DateTime now, CancellationToken token)
        {
            var files = Copies();
            if (files.Length <= (Tiered ? 1 : Keep)) return;
            if (!TryTimestamp(Path.GetFileName(published), out var stamp) || !files.Contains(published)) return;
            if (stamp > now) now = stamp;
            // A single candidate in a retained time slot is never removed. Avoid
            // opening and hashing the entire month of large manuscripts on every tick.
            var occupied = new HashSet<long>();
            var crowded = new HashSet<long>();
            if (Tiered)
                foreach (string file in files)
                {
                    token.ThrowIfCancellationRequested();
                    if (!TryTimestamp(Path.GetFileName(file), out var utc)) continue;
                    var slot = Bucket(now, utc);
                    if (slot >= 0 && !occupied.Add(slot)) crowded.Add(slot);
                }
            int verified = 0;
            var buckets = new HashSet<long>();
            string folder = Path.Combine(Folder, "Details");
            FileStream guard = null;
            try
            {
                foreach (string path in files)
                {
                    token.ThrowIfCancellationRequested();
                    if (!TryTimestamp(Path.GetFileName(path), out var created) || created > now) continue;
                    long slot = Bucket(now, created);
                    if (Tiered && slot >= 0 && !crowded.Contains(slot)) continue;
                    if (BackupDetails.Load(folder, path).Pinned || !Intact(path)) continue;
                    if (Tiered ? slot >= 0 && buckets.Add(slot) : ++verified <= Keep) continue;
                    if (path == published) continue;
                    token.ThrowIfCancellationRequested();
                    if (guard == null)
                    {
                        PackageReader.ValidateLocal(published);
                        guard = File.OpenRead(published);
                        if (!published.EndsWith("_" + Digest(guard) + ".docx", StringComparison.Ordinal)) return;
                    }
                    using (BackupDetails.Lock(folder))
                    {
                        if (ReadMinutes(out bool tiered) != Minutes || tiered != Tiered) return;
                        CheckSource();
                        if (BackupDetails.Load(folder, path).Pinned || !Intact(path)) continue;
                        token.ThrowIfCancellationRequested();
                        BackupDetails.Remove(folder, path);
                    }
                }
            }
            finally { guard?.Dispose(); }
        }
    }
}

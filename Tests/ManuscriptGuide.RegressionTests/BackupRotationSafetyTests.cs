using System;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static async Task TestLockedRotation(string root)
        {
            var token = CancellationToken.None;
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "unchanged");
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(root, "timed"), DateTime.UtcNow);
            plan.Configure(5, DateTime.UtcNow);
            for (int i = 0; i < 10; i++)
            {
                source.Xml = FlatOpc.Replace("fixture123", "edit" + i);
                CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "setup snapshot missing");
            }
            string[] Copies() => Directory.GetFiles(plan.Folder, "mg_*.docx").OrderByDescending(p => p).ToArray();
            var originals = Copies();
            using (File.Open(originals.First(), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "locked latest snapshot blocked backup");
                CheckBackup(Copies().Length == 11 && File.Exists(originals.Last()), "locked snapshot counted as verified");
            }
            File.AppendAllText(Copies().First(), "edited by author");
            CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "modified latest snapshot blocked backup");
            CheckBackup(Copies().Length == 11 && File.Exists(originals.First()), "edited snapshot counted as verified");
        }

        private static async Task TestTimedBackup(string root)
        {
            var now = DateTime.UtcNow;
            var token = CancellationToken.None;
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "on disk");
            string folder = Path.Combine(root, "timed");
            var plan = new TimedBackupPlan(source.FullName, folder, now);
            await plan.RunIfDueAsync(source, now.AddDays(1), token);
            CheckBackup(!Directory.Exists(folder) && source.ExportCalls == 0, "enabled by default");
            plan.Configure(5, now);
            plan = new TimedBackupPlan(source.FullName, folder, now);
            var other = new TimedBackupPlan(Path.Combine(root, "other", "sample.docx"), folder, now);
            CheckBackup(plan.Minutes == 5 && other.Minutes == 0 && other.Folder != plan.Folder, "path isolation");
            await plan.RunIfDueAsync(source, now.AddMinutes(4), token);
            CheckBackup(source.ExportCalls == 0, "ran early");
            var first = plan.RunIfDueAsync(source, plan.DueUtc, token);
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            await first;
            CheckBackup(source.ExportCalls == 1, "overlapping jobs");
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            string[] Copies() => Directory.GetFiles(plan.Folder, "mg_*.docx");
            CheckBackup(Copies().Length == 1, "missing or duplicate snapshot: " + plan.Status);
            string edited = Copies().Single();
            File.AppendAllText(edited, "user changes");
            string manual = Path.Combine(plan.Folder, "sample_backup_001.docx");
            File.WriteAllText(manual, "unrelated");
            for (int i = 0; i < 12; i++)
            {
                source.Xml = FlatOpc.Replace("fixture123", "change" + i);
                await plan.RunIfDueAsync(source, plan.DueUtc, token);
            }
            CheckBackup(Copies().Length == 11 && File.Exists(edited) && File.Exists(manual), "unsafe rotation");
            CheckBackup(!source.Saved && source.SaveCalls == 0 && File.ReadAllText(source.FullName) == "on disk", "original changed");
            plan.Configure(0, now);
            CheckBackup(new TimedBackupPlan(source.FullName, folder, now).Minutes == 0, "disable not persisted");
        }

        private static async Task TestTimedFailure(string root)
        {
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), CanExportDocx = false };
            File.WriteAllText(source.FullName, "on disk");
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(root, "timed"), DateTime.UtcNow);
            plan.Configure(10, DateTime.UtcNow);
            await plan.RunIfDueAsync(source, plan.DueUtc, CancellationToken.None);
            CheckBackup(source.ExportCalls == 0 && plan.Status != null, "protected saved document exported");
            source.CanExportDocx = true;
            source.OnExport = () => source.FullName = Path.Combine(root, "another.docx");
            await plan.RunIfDueAsync(source, plan.DueUtc, CancellationToken.None);
            CheckBackup(source.ExportCalls == 1, "path change fixture never ran");
            try { await plan.RunIfDueAsync(source, plan.DueUtc, new CancellationToken(true)); }
            catch (OperationCanceledException) { }
            CheckBackup(!plan.Running && Directory.GetFiles(plan.Folder).Length == 1 && source.SaveCalls == 0,
                "published cancelled or stale snapshot");
        }

        private static string WithBackupPart(string name, string type, string data)
        {
            return FlatOpc.Replace("</pkg:package>", "<pkg:part pkg:name=\"" + name +
                "\" pkg:contentType=\"" + type + "\">" + data + "</pkg:part></pkg:package>");
        }

        private static async Task TestBackupPermissions(string root)
        {
            CheckBackup(DocumentBackupService.AllowPermissionFallback(OneDrivePath), "personal OneDrive rejected");
            CheckBackup(DocumentBackupService.AllowPermissionFallback(Path.Combine(root, "sample.docx")),
                "local Word adapter rejected");
            foreach (var url in new[] { SharePointPath, "http://d.docs.live.net/a.docx",
                "https://d.docs.live.net.example.org/a.docx", "https://example.org@d.docs.live.net/a.docx",
                "https://d.docs.live.net:444/a.docx", @"\\server\share\sample.docx" })
                CheckBackup(!DocumentBackupService.AllowPermissionFallback(url), "ambiguous IRM authority accepted");

            const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            await ExpectBackupFailure(root, "sensitivity label", new BackupSource {
                Xml = WithBackupPart("/docProps/custom.xml", "application/xml",
                    "<pkg:xmlData><Properties><property name=\"MSIP_Label_test_Enabled\"/></Properties></pkg:xmlData>")
            }, 1);
            await ExpectBackupFailure(root, "enforced protection", new BackupSource {
                Xml = WithBackupPart("/word/settings.xml", "application/xml",
                    "<pkg:xmlData><w:settings xmlns:w=\"" + w +
                    "\"><w:documentProtection w:enforcement=\"1\"/></w:settings></pkg:xmlData>")
            }, 1);
            await ExpectBackupFailure(root, "macro binary", new BackupSource {
                Xml = WithBackupPart("/word/vbaProject.bin", "application/octet-stream",
                    "<pkg:binaryData>QQ==</pkg:binaryData>")
            }, 1);
            var revoked = new BackupSource();
            revoked.OnExport = () => revoked.CanExportDocx = false;
            await ExpectBackupFailure(root, "permission revoked", revoked, 1);
        }

        private static async Task TestBackupMedia(string root)
        {
            const string name = "/word/media/fixture.bin";
            const string type = "application/octet-stream";
            await ExpectBackupFailure(root, "embedded picture without relationship", new BackupSource {
                Xml = FlatOpc.Replace("</w:r>", "<a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                    "r:embed=\"rId404\"/></w:r>")
            }, 1);
            await ExpectBackupFailure(root, "missing image payload", new BackupSource {
                Xml = WithBackupPart("/word/media/broken.png", "image/png", "<pkg:xmlData><x/></pkg:xmlData>")
            }, 1);
            foreach (string data in new[] { "", "  ", "not!base64" })
                await ExpectBackupFailure(root, "invalid binary", new BackupSource {
                    Xml = WithBackupPart(name, type, "<pkg:binaryData>" + data + "</pkg:binaryData>")
                }, 1);

            byte[] original = new byte[2 * 81920 + 37];
            new Random(42).NextBytes(original);
            var source = new BackupSource
            {
                Xml = WithBackupPart(name, type, "<pkg:binaryData>" +
                    Convert.ToBase64String(original, Base64FormattingOptions.InsertLineBreaks) + "</pkg:binaryData>")
            };
            string backup = await DocumentBackupService.CreateAsync(source, root, CancellationToken.None);
            using (var package = Package.Open(backup, FileMode.Open, FileAccess.Read))
            using (var input = package.GetPart(new Uri(name, UriKind.Relative)).GetStream(FileMode.Open, FileAccess.Read))
            using (var result = new MemoryStream())
            {
                input.CopyTo(result);
                CheckBackup(original.SequenceEqual(result.ToArray()), "embedded binary bytes changed");
            }
        }

        private static async Task TestBackupLongDestination(string root)
        {
            // Only the generated backup filename would exceed legacy MAX_PATH.
            string directory = Path.Combine(root, new string('b', Math.Max(1, 214 - root.Length)));
            Directory.CreateDirectory(directory);
            var source = new BackupSource { FullName = Path.Combine(directory, "sample.docx") };
            byte[] original = { 5, 6, 7 };
            File.WriteAllBytes(source.FullName, original);
            string recovery = Path.Combine(root, "recovery");
            string backup = await DocumentBackupService.CreateAsync(source, recovery, CancellationToken.None);
            CheckBackup(Path.GetDirectoryName(backup) == BackupIdentity.Resolve(source.FullName, recovery).Folders.Points &&
                File.ReadAllBytes(backup).SequenceEqual(original),
                "long destination did not fall back to an exact local copy");
            CheckBackup(source.SaveCalls == 0 && source.ExportCalls == 0, "unexpected long-path side effects");
            CheckBackupFiles(root, recovery, new[] { source.FullName, backup }, "long destination");
        }

        // Inject changes on the caller's synchronization context immediately
        // after the worker finishes writing and before publication.
        private sealed class VersionedBackupSource : IBackupSource
        {
            internal string PathOrUrl;
            internal Action OnVersionCheck;
            private int reads;
            public string FullName
            {
                get
                {
                    if (++reads == 2) OnVersionCheck?.Invoke();
                    return PathOrUrl;
                }
            }
            public string Name => "sample.docx";
            public bool Saved => true;
            public bool ReadOnly => false;
            public bool CanExportDocx => true;
            public void Save() => throw new BackupCheckException("unexpected save");
            public string ExportFlatOpc() => FlatOpc;
        }

        private static async Task TestBackupSourceChanges(string root)
        {
            string local = Path.Combine(root, "sample.docx");
            foreach (bool saved in new[] { false, true })
                await ExpectBackupFailure(root, "missing local source", new BackupSource {
                    FullName = local, Saved = saved
                }, 0);
            string recovery = Path.Combine(root, "recovery");
            var source = new VersionedBackupSource { PathOrUrl = local };
            File.WriteAllBytes(local, new byte[] { 1, 2, 3 });
            var stamp = File.GetLastWriteTimeUtc(local);
            bool changed = false;
            source.OnVersionCheck = () =>
            {
                File.WriteAllBytes(local, new byte[] { 3, 2, 1 });
                File.SetLastWriteTimeUtc(local, stamp.AddMinutes(-5));
                changed = true;
            };
            bool rejected = false;
            try { await DocumentBackupService.CreateAsync(source, recovery, CancellationToken.None); }
            catch (IOException) { rejected = true; }
            CheckBackup(changed && rejected, "changed source was published");
            rejected = false;
            using (new FileStream(local, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                try { await DocumentBackupService.CreateAsync(new BackupSource { FullName = local }, recovery, CancellationToken.None); }
                catch (IOException) { rejected = true; }
            }
            CheckBackup(rejected &&
                Directory.GetFiles(root, "*", SearchOption.AllDirectories).Length == 1, "source failure retried or left files");
        }

        private static async Task TestBackupIsolation(string root)
        {
            bool locked = false;
            var source = new VersionedBackupSource { PathOrUrl = OneDrivePath };
            source.OnVersionCheck = () =>
            {
                string temp = Directory.GetFiles(root, "*.part").Single();
                try
                {
                    using (new FileStream(temp, FileMode.Open, FileAccess.Write, FileShare.ReadWrite)) { }
                }
                catch (IOException) { locked = true; }
            };
            string backup = await DocumentBackupService.CreateAsync(source, root, CancellationToken.None);
            CheckBackup(locked && File.Exists(backup) && Directory.GetFiles(root).Length == 0,
                "verified temporary file was replaceable or not fully published");
            CheckBackupFiles(root, root, new[] { backup }, "exclusive publication");
        }
    }
}

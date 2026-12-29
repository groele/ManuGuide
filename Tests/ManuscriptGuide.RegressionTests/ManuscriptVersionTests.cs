using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void VersionDenied(Action action)
        {
            try { action(); }
            catch (InvalidOperationException) { return; }
            throw new BackupCheckException("An unsafe version operation was accepted");
        }

        private static string VersionDoc(string root, string name, string text)
        {
            string doc = PackageDoc(root, "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>").Path;
            string target = Path.Combine(root, name + ".docx");
            using (var stream = File.Open(doc, FileMode.Open, FileAccess.ReadWrite))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Update))
            {
                using (var writer = new StreamWriter(zip.CreateEntry("[Content_Types].xml").Open()))
                    writer.Write("<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
                        "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>" +
                        "<Override PartName='/word/document.xml' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/></Types>");
                using (var writer = new StreamWriter(zip.CreateEntry("_rels/.rels").Open()))
                    writer.Write("<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" +
                        "<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' " +
                        "Target='word/document.xml'/></Relationships>");
            }
            File.Copy(doc, target, true);
            return target;
        }

        private static void RunManuscriptVersionTests()
        {
            var ct = CancellationToken.None;
            RunBackupTest("Git checkpoints keep full original bytes, literal messages, isolation and lost-file recovery", root =>
            {
                var path = VersionDoc(root, "校对 实验 & (2)", "Before");
                var bytes = File.ReadAllBytes(path);
                var repo = new ManuscriptVersionStore(path, Path.Combine(root,"库"));
                CheckBackup(repo.History(ct).Count == 0 && !Directory.Exists(repo.Repository), "created repo on read");
                const string note = "返修 1  [材料] & 'test' $(x) %PATH%";
                var a = repo.Commit(note, ct);
                VersionDenied(() => repo.Commit("duplicate", ct));
                VersionDenied(() => repo.Restore(a.Id, path, ct));
                CheckBackup(File.ReadAllBytes(path).SequenceEqual(bytes) && !Directory.Exists(Path.Combine(root,".git")),
                    "wrote to input or parent folder");
                VersionDoc(root, "校对 实验 & (2)", "After");
                string current = repo.Compare(a.Id, null, ct);
                var b = repo.Commit("修改摘要", ct);
                var history = repo.History(ct);
                CheckBackup(history.Count == 2 && history[0].Id == b.Id && history[1].Message == note &&
                    repo.History(1,ct).Single().Id == a.Id && repo.History(2,ct).Count == 0 &&
                    current == repo.Compare(a.Id,b.Id,ct) && current.Contains("After") && current.Contains("Before"),
                    "comparison or metadata mismatch");
                var other = new ManuscriptVersionStore(Path.Combine(root, "other.docx"), Path.Combine(root,"库"));
                CheckBackup(!other.History(ct).Any(), "other history leaked");
                var copy = Path.Combine(root,"copy.docx");
                File.Move(path, path + ".moved");
                repo.Restore(a.Id, copy, ct);
                VersionDenied(() => repo.Restore(b.Id, copy, ct));
                VersionDenied(() => repo.Restore(a.Id, path, ct));
                CheckBackup(bytes.SequenceEqual(File.ReadAllBytes(copy)) && !File.Exists(path), "overwrote lost input");
                return Task.CompletedTask;
            });

            RunBackupTest("Git rejects malformed entries, argument injection, cancelled saves and incompatible preferences", root =>
            {
                string path = Path.Combine(root,"bad.docx");
                File.WriteAllText(path, "bad");
                var store = new ManuscriptVersionStore(path, Path.Combine(root,"prefs"));
                VersionDenied(() => store.Commit("bad",ct));
                VersionDenied(() => store.Commit("one\ntwo",ct));
                VersionDenied(() => store.Commit(new string('x',121),ct));
                VersionDenied(() => store.Compare("--help", null,ct));
                try { store.Commit("note", new CancellationToken(true)); throw new BackupCheckException("missed cancellation"); }
                catch (OperationCanceledException) { }
                CheckBackup(!Directory.Exists(store.Repository), "created repo for malformed input");
                foreach (var url in new[] { "http://git.example.com/a/b", "file:///C:/other", "https://pass@git.example.com/a/b",
                    "https://git.example.com/a/b?token=secret", "https://git.example.com/a/b\" --verbose", "https://localhost/a/b" })
                    VersionDenied(() => new VersionProfile(VersionMode.PrivateGit,url,"x"));
                const string safe = "https://git.example.com/team/project.git";
                VersionDenied(() => new VersionProfile(VersionMode.PrivateGit,safe,"../paper"));
                var saved = new VersionProfile(VersionMode.PrivateGit,safe,"Paper_test-2");
                store.SaveProfile(saved);
                CheckBackup(store.LoadProfile().Target == safe && store.ModeLabel == "私有 Git", "lost private Git settings");
                store.SaveProfile(new VersionProfile(VersionMode.Folder,root,"article_1"));
                CheckBackup(store.LoadProfile().Project == "article_1" && store.ModeLabel == "网盘同步","folder mode");
                store.SaveProfile(new VersionProfile(VersionMode.Local,null,null));
                CheckBackup(store.ModeLabel == "本地模式" && !Directory.Exists(store.Repository),"local did not detach");
                return Task.CompletedTask;
            });

            foreach (bool drive in new[] { true, false })
            {
                RunBackupTest((drive ? "Drive bundle" : "Private Git with isolated bare transport") +
                    " supports bidirectional sync, rejects stale plans, preserves divergent branches and original files", root =>
                {
                    var shared = Directory.CreateDirectory(Path.Combine(root,"shared")).FullName;
                    var opts = new VersionProfile(drive ? VersionMode.Folder : VersionMode.PrivateGit,
                        drive ? shared : "https://example.org/team/library.git","test-1");
                    var path = VersionDoc(root, "A", "Original");
                    var pathB = Path.Combine(root,"B.docx");
                    var a = new ManuscriptVersionStore(path, Path.Combine(root,"A"));
                    var b = new ManuscriptVersionStore(pathB, Path.Combine(root,"B"));
                    if (!drive) TestGit(shared,"init --bare --initial-branch=main",null);
                    VersionSyncPlan Inspect(ManuscriptVersionStore store) => drive ? store.Inspect(opts, null,ct) :
                        store.Inspect(new PrivateGitChannel(store,opts,(args,token) => TestGit(store.Repository,args,shared)),ct);
                    var x = a.Commit("起点",ct);
                    a.Upload(Inspect(a),ct);
                    var inspect = Inspect(b);
                    CheckBackup(inspect.CanDownload && !inspect.CanUpload && !File.Exists(pathB) && b.History(ct).Count == 0,
                        "preview changed local state");
                    b.Download(inspect,ct);
                    CheckBackup(b.History(ct).Single().Id == x.Id && !File.Exists(pathB), "remote import modified the Word file");
                    VersionDoc(root,"B","Step two");
                    var y = b.Commit("第二个节点",ct);
                    var stale = Inspect(b);
                    VersionDoc(root,"B","Step three");
                    var z = b.Commit("第三个节点",ct);
                    VersionDenied(() => b.Upload(stale,ct));
                    var latest = Inspect(b);
                    CheckBackup(latest.CanUpload && latest.Summary.Contains("2 个"),"incorrect ahead count");
                    b.Upload(latest,ct);
                    if (drive)
                        File.SetLastWriteTimeUtc(Path.Combine(shared,opts.Project+"-"+x.Id+".bundle"),DateTime.UtcNow.AddHours(2));
                    var receive = Inspect(a);
                    a.Download(receive,ct);
                    CheckBackup(a.History(ct)[1].Id == y.Id && a.History(ct)[0].Id == z.Id &&
                        PackageReader.ReadText(path,ct).Contains("Original"),"fast-forward replaced current file");
                    VersionDoc(root,"A","New A");
                    VersionDoc(root,"B","New B");
                    var local = a.Commit("独立修改 A",ct);
                    b.Commit("独立修改 B",ct);
                    var waiting = Inspect(a);
                    b.Upload(Inspect(b),ct);
                    VersionDenied(() => a.Upload(waiting,ct));
                    var conflict = Inspect(a);
                    CheckBackup(!conflict.CanUpload && !conflict.CanDownload && conflict.Summary.Contains("分叉"), "conflict lost");
                    VersionDenied(() => a.Upload(conflict,ct));
                    VersionDenied(() => a.Download(conflict,ct));
                    string copy = Path.Combine(root,"remote.docx");
                    a.RestoreRemote(conflict,copy,ct);
                    CheckBackup(File.ReadAllBytes(copy).SequenceEqual(File.ReadAllBytes(pathB)) &&
                        a.History(ct).First().Id == local.Id && PackageReader.ReadText(path,ct).Contains("New A"),
                        "conflict resolution changed a branch");
                    if (drive)
                    {
                        string original = Path.Combine(shared,opts.Project + "-" + x.Id + ".bundle");
                        CheckBackup(Directory.GetFiles(shared).Length == 3 && a.Inspect(opts,original,ct).Remote == x.Id,
                            "immutable archive missing");
                        string branch = Path.Combine(shared, opts.Project + "-" + local.Id + ".bundle");
                        a.Run("bundle create --version=2 split.bundle refs/heads/main",ct);
                        File.Move(Path.Combine(a.Repository,"split.bundle"),branch);
                        VersionDenied(() => Inspect(a));
                        CheckBackup(!a.Inspect(opts,branch,ct).CanUpload, "upload enabled for explicit selection");
                        File.WriteAllText(original, "broken");
                        VersionDenied(() => a.Inspect(opts,original,ct));
                    }
                    else CheckBackup(TestGit(shared,"for-each-ref --format=%(refname)",null) == opts.Branch,
                        "wrote other remote refs");
                    return Task.CompletedTask;
                });
            }
        }

        // Only the transport changes. The private channel still executes real Git push/fetch
        // against a disposable repository, without a network connection or user credentials.
        private static string TestGit(string repository, string arguments, string other)
        {
            string remote = other == null ? "" : "-c remote.manuguide.url=\"" + other.Replace('\\','/') + "\" ";
            var info = new ProcessStartInfo("git.exe", "--no-pager -c core.hooksPath=NUL -c init.templateDir= " + remote + arguments)
            {
                UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = repository,
                RedirectStandardOutput = true, RedirectStandardError = true
            };
            foreach (string key in info.EnvironmentVariables.Keys.Cast<string>().Where(k => k.StartsWith("GIT_")).ToArray())
                info.EnvironmentVariables.Remove(key);
            info.EnvironmentVariables["GIT_CONFIG_NOSYSTEM"] = "1";
            info.EnvironmentVariables["GIT_CONFIG_GLOBAL"] = "NUL";
            info.EnvironmentVariables["GIT_ALLOW_PROTOCOL"] = "file";
            using (var git = Process.Start(info))
            {
                var output = git.StandardOutput.ReadToEndAsync();
                var error = git.StandardError.ReadToEndAsync();
                // A cold Windows runner may need extra time to start the local Git helpers.
                // Bound the disposable transport separately from product and network timeouts.
                const int fixtureTimeoutMs = 60000;
                if (!git.WaitForExit(fixtureTimeoutMs))
                {
                    try { git.Kill(); } catch (InvalidOperationException) { }
                    string operation = new[] { "init", "for-each-ref", "fetch", "push", "ls-remote" }
                        .FirstOrDefault(verb => arguments.Split(' ').Contains(verb)) ?? "transport";
                    throw new BackupCheckException("Isolated Git " + operation + " exceeded 60 s");
                }
                Task.WaitAll(output,error);
                if (git.ExitCode != 0) throw new BackupCheckException("Isolated test Git exited " + git.ExitCode);
                return output.Result.TrimEnd('\r','\n');
            }
        }
    }
}

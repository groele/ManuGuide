using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunGitTransportTests()
        {
            var ct = CancellationToken.None;
            RunBackupTest("Git batch validates every DOCX, rejects a bad middle version and reuses known remote tips", root =>
            {
                var path = VersionDoc(root, "历史", "First");
                var store = new ManuscriptVersionStore(path, Path.Combine(root, "versions"));
                var first = store.Commit("First", ct);
                string Blob() => store.Run("hash-object --stdin -w", ct, File.ReadAllBytes(path));
                string a = Blob();
                VersionDoc(root, "历史", "Second");
                var second = store.Commit("Second", ct);
                string b = Blob();
                string bad = store.Run("hash-object --stdin -w", ct, Encoding.UTF8.GetBytes("invalid document"));
                string missing = new string('a', 40);
                store.ValidateBlobs(new[] { a, b, a }, ct);
                VersionDenied(() => store.ValidateBlobs(new[] { a, bad, b }, ct));
                VersionDenied(() => store.ValidateBlobs(new[] { first.Id }, ct));
                VersionDenied(() => store.ValidateBlobs(new[] { missing }, ct));
                VersionDenied(() => store.ValidateBlobs(new[] { a + "\n" + b }, ct));
                try
                {
                    store.ValidateBlobs(new[] { a }, new CancellationToken(true));
                    throw new BackupCheckException("batch ignored cancellation");
                }
                catch (OperationCanceledException) { }
                int calls = 0;
                var profile = new VersionProfile(VersionMode.PrivateGit, "https://example.org/unit/test.git", "sample");
                var channel = new PrivateGitChannel(store, profile, (arguments, _) =>
                {
                    if (arguments != "ls-remote --refs manuguide " + profile.Branch)
                        throw new BackupCheckException("fetched a known object");
                    calls++;
                    return first.Id + "\t" + profile.Branch;
                });
                CheckBackup(channel.Inspect(ct) == first.Id && calls == 1 && !store.HasCommit(missing, ct) &&
                    store.Head(ct) == second.Id, "known-tip inspection changed the local branch or repeated transport");
                return Task.CompletedTask;
            });

            RunBackupTest("Git frames reject wrong IDs, types, lengths, content, truncation and trailing data", root =>
            {
                var git = new ManuscriptGitProcess(root);
                git.Run("init --bare --initial-branch=main --object-format=sha1", null, 4096, ct);
                var bytes = new byte[196613];
                new Random(451).NextBytes(bytes);
                var id = Encoding.ASCII.GetString(git.Run("hash-object --stdin -w", bytes, 128, ct)).Trim();
                var prefix = Encoding.ASCII.GetBytes(id + " blob 196613\n");
                var valid = prefix.Concat(bytes).Concat(new byte[] { 10 }).ToArray();
                byte[] ReadFrame(byte[] frame)
                {
                    using (var stream = new MemoryStream(frame, false))
                        return ManuscriptVersionStore.ReadBlobFrames(stream, new[] { id }, false, ct);
                }
                CheckBackup(ReadFrame(valid).SequenceEqual(bytes), "binary blob changed");
                VersionDenied(() => ReadFrame(valid.Take(valid.Length - 1).ToArray()));
                VersionDenied(() => ReadFrame(valid.Take(valid.Length - 3).ToArray()));
                VersionDenied(() => ReadFrame(valid.Concat(new byte[] { 10 }).ToArray()));
                foreach (string header in new[] { id + " blob 67108865", id + " blob 0", id + " blob -1",
                    id + " missing", id + " tree 196613", new string('b', 40) + " blob 196613", new string('x', 128) })
                    VersionDenied(() => ReadFrame(Encoding.ASCII.GetBytes(header + "\n").Concat(bytes).Concat(new byte[] { 10 }).ToArray()));
                valid[prefix.Length + 32769] ^= 1;
                VersionDenied(() => ReadFrame(valid));
                return Task.CompletedTask;
            });

            RunBackupTest("Git HTTPS resolves the scoped URL offline and rejects local remote overrides", root =>
            {
                var git = new ManuscriptGitProcess(root);
                git.Run("init --bare --initial-branch=main --object-format=sha1", null, 4096, ct);
                // --get-url only expands the URL. It does not contact the server or invoke a credential helper.
                const string command = "ls-remote --get-url manuguide refs/heads/main";
                const string address = "https://example.org/unit/test.git";
                string Resolve(string url) => Encoding.UTF8.GetString(git.RunRemote(command, url, 4096, ct)).Trim();
                var config = Path.Combine(root, "config");
                var original = File.ReadAllBytes(config);
                VersionDenied(() => Resolve("https://user@example.org/unit/test.git"));
                VersionDenied(() => Resolve(address + "?token=invalid"));
                VersionDenied(() => Resolve("file:///C:/folder"));
                if (git.HasCredentialManager)
                    CheckBackup(Resolve(address) == address, "temporary HTTPS URL changed");
                else VersionDenied(() => Resolve(address));
                CheckBackup(File.ReadAllBytes(config).SequenceEqual(original), "remote persisted in bare repository");
                File.AppendAllText(config, "\n[remote \"manuguide\"]\n\tpushurl = https://example.org/other/test.git\n");
                VersionDenied(() => Resolve(address));
                return Task.CompletedTask;
            });
        }
    }
}

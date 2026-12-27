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
        private static void RunHistoryIntegrityTests()
        {
            var token = CancellationToken.None;
            foreach (bool drive in new[] { true, false })
            {
                string label = drive ? "Drive package" : "Private Git (isolated bare transport)";
                RunBackupTest(label + " rejects extra files, invalid intermediate DOCX and merges in either direction", root =>
                {
                    var path = VersionDoc(root, "author", "Original");
                    var source = new ManuscriptVersionStore(path, Path.Combine(root, "author"));
                    var reader = new ManuscriptVersionStore(Path.Combine(root, "copy.docx"), Path.Combine(root, "reader"));
                    string first = source.Commit("Original", token).Id;
                    string firstTree = source.Run("rev-parse " + first + "^{tree}", token);
                    var original = File.ReadAllBytes(path);
                    string Blob(byte[] bytes) => source.Run("hash-object -w --stdin", token, bytes);
                    string Tree(string blob, string extra = "") => source.Run("mktree", token, Encoding.ASCII.GetBytes(
                        extra + "100644 blob " + blob + "\tmanuscript.docx\n"));
                    string Node(string tree, string parents) => source.Run("commit-tree " + tree + " -p " + parents,
                        token, Encoding.UTF8.GetBytes("Test node\n"));
                    string broken = Blob(Encoding.UTF8.GetBytes("Not a DOCX"));
                    string second = Blob(File.ReadAllBytes(VersionDoc(root, "second", "Another paragraph")));
                    string clean = Tree(second);
                    string removed = Tree(second, "100644 blob " + broken + "\textra.txt\n");
                    string sibling = Node(clean, first);
                    string[] bad = {
                        Node(firstTree, Node(removed, first)),
                        Node(firstTree, Node(Tree(broken), first)),
                        Node(firstTree, first + " -p " + sibling)
                    };
                    for (int i = 0; i < bad.Length; i++)
                    {
                        string shared = Directory.CreateDirectory(Path.Combine(root, "shared" + i)).FullName;
                        var profile = IntegrityProfile(drive, shared);
                        source.Run("update-ref " + ManuscriptVersionStore.Main + " " + bad[i], token);
                        VersionDenied(() => source.ValidateHistory(bad[i], token));
                        VersionDenied(() => IntegrityInspect(source, profile, shared, token));
                        CheckBackup(drive ? !Directory.EnumerateFiles(shared).Any() :
                            TestGit(shared, "for-each-ref --format=%(refname)", null) == "", "inspection published a broken chain");

                        // Publish using the fixture transport only, bypassing the candidate's outgoing checks.
                        if (drive)
                        {
                            source.Run("bundle create --version=2 test.bundle " + ManuscriptVersionStore.Main, token);
                            File.Move(Path.Combine(source.Repository, "test.bundle"), Path.Combine(shared, profile.Project + "-" + bad[i] + ".bundle"));
                        }
                        else TestGit(source.Repository, "push --porcelain manuguide " + bad[i] + ":" + profile.Branch, shared);
                        VersionDenied(() => IntegrityInspect(reader, profile, shared, token));
                        CheckBackup(reader.Head(token) == null && !File.Exists(Path.Combine(root, "copy.docx")) &&
                            original.SequenceEqual(File.ReadAllBytes(path)), "rejected sync changed a branch or document");
                    }
                    return Task.CompletedTask;
                });

                RunBackupTest(label + " rechecks lost intermediate objects before upload and fast-forward", root =>
                {
                    string shared = Directory.CreateDirectory(Path.Combine(root, "shared")).FullName;
                    var profile = IntegrityProfile(drive, shared);
                    string path = VersionDoc(root, "paper", "First");
                    var store = new ManuscriptVersionStore(path, Path.Combine(root, "repo"));
                    string first = store.Commit("First", token).Id;
                    VersionDoc(root, "paper", "Second");
                    string middle = store.Commit("Second", token).Id;
                    string blob = store.Run("rev-parse " + middle + ":manuscript.docx", token);
                    string loose = Path.Combine(store.Repository, "objects", blob.Substring(0, 2), blob.Substring(2));
                    VersionDoc(root, "paper", "Third");
                    string last = store.Commit("Third", token).Id;
                    var original = File.ReadAllBytes(path);
                    var send = IntegrityInspect(store, profile, shared, token);
                    CheckBackup(send.CanUpload, "valid outgoing history blocked");
                    File.Move(loose, loose + ".held");
                    try { VersionDenied(() => store.Upload(send, token)); }
                    finally { File.Move(loose + ".held", loose); }
                    CheckBackup(drive ? !Directory.EnumerateFiles(shared).Any() :
                        TestGit(shared, "for-each-ref --format=%(refname)", null) == "", "missing object still published");

                    store.Upload(IntegrityInspect(store, profile, shared, token), token);
                    store.Run("update-ref " + ManuscriptVersionStore.Main + " " + first + " " + last, token);
                    var receive = IntegrityInspect(store, profile, shared, token);
                    CheckBackup(receive.CanDownload && receive.Remote == last, "valid incoming history blocked");

                    // A bundle import can also cache the same objects in a pack. Set it aside so
                    // only one intermediate document is missing. All commits and trees remain.
                    string pack = Path.Combine(store.Repository, "objects", "pack");
                    bool packed = Directory.Exists(pack);
                    if (packed) Directory.Move(pack, pack + ".held");
                    File.Move(loose, loose + ".held");
                    try
                    {
                        CheckBackup(store.HasCommit(last, token), "fixture lost the tip commit");
                        VersionDenied(() => store.Download(receive, token));
                    }
                    finally
                    {
                        File.Move(loose + ".held", loose);
                        if (packed) Directory.Move(pack + ".held", pack);
                    }
                    CheckBackup(store.Head(token) == first && original.SequenceEqual(File.ReadAllBytes(path)),
                        "broken download changed the current branch or Word file");
                    store.Download(IntegrityInspect(store, profile, shared, token), token);
                    CheckBackup(store.Head(token) == last, "retry after object recovery failed");
                    return Task.CompletedTask;
                });
            }
        }

        private static VersionProfile IntegrityProfile(bool drive, string shared)
        {
            if (drive) return new VersionProfile(VersionMode.Folder, shared, "history");
            TestGit(shared, "init --bare --initial-branch=main", null);
            return new VersionProfile(VersionMode.PrivateGit, "https://example.org/team/library.git", "history");
        }

        private static VersionSyncPlan IntegrityInspect(ManuscriptVersionStore store, VersionProfile profile,
            string shared, CancellationToken token) => profile.Mode == VersionMode.Folder
            ? store.Inspect(profile, null, token)
            : store.Inspect(new PrivateGitChannel(store, profile, (args, ct) => TestGit(store.Repository, args, shared)), token);
    }
}

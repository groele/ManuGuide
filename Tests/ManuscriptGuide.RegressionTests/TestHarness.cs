using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void Run(string name, Action test)
        {
            try
            {
                test();
                Console.WriteLine("PASS  " + name);
            }
            catch (Exception ex)
            {
                failures++;
                Console.WriteLine("FAIL  " + name + ": " + ex.Message);
            }
        }

        private static void RunBackupTest(string name, Func<string, System.Threading.Tasks.Task> test)
        {
            Run(name, () =>
            {
                string parent = Directory.Exists("work") ? Path.GetFullPath("work") : Path.GetTempPath();
                string leaf = "mg-backup-" + Guid.NewGuid().ToString("N");
                string root = Path.GetFullPath(Path.Combine(parent, leaf));
                if (Directory.Exists(root)) throw new InvalidOperationException("Backup fixture already exists");
                string stage = "setup";
                Exception initial = null;
                try
                {
                    Directory.CreateDirectory(root);
                    stage = "test";
                    try { RunDispatcherOperation(() => test(root)); }
                    catch (Exception error) { initial = error; throw; }
                    finally
                    {
                        // Never delete a caller-provided parent or a pre-existing directory.
                        if (Directory.Exists(root) && Path.GetFileName(root) == leaf &&
                            (File.GetAttributes(root) & FileAttributes.ReparsePoint) == 0)
                        {
                            // Git marks loose objects and pack files read-only on Windows. Only
                            // normalize files inside the uniquely allocated test directory.
                            void ClearFixtureAttributes(DirectoryInfo dir)
                            {
                                foreach (var entry in dir.EnumerateFileSystemInfos())
                                {
                                    if ((entry.Attributes & FileAttributes.ReparsePoint) != 0) continue;
                                    if (entry is DirectoryInfo child) ClearFixtureAttributes(child);
                                    else if ((entry.Attributes & FileAttributes.ReadOnly) != 0)
                                        entry.Attributes &= ~FileAttributes.ReadOnly;
                                }
                            }
                            if (initial == null) stage = "cleanup";
                            // Git or a scanner can briefly keep a loose object open. Only
                            // retry sharing, locking or directory-not-empty errors here.
                            for (int attempt = 0; Directory.Exists(root); ++attempt)
                            {
                                if ((File.GetAttributes(root) & FileAttributes.ReparsePoint) != 0)
                                    throw new BackupCheckException("Unexpected fixture directory link");
                                try
                                {
                                    ClearFixtureAttributes(new DirectoryInfo(root));
                                    Directory.Delete(root, true);
                                    break;
                                }
                                catch (IOException busy) when (attempt < 5 &&
                                    (busy.HResult == unchecked((int)0x80070020) ||
                                     busy.HResult == unchecked((int)0x80070021) ||
                                     busy.HResult == unchecked((int)0x80070091)))
                                {
                                    System.Threading.Thread.Sleep(100 << attempt);
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    // Service and filesystem errors can include document names or paths.
                    var cause = initial ?? ex;
                    if (cause is BackupCheckException check) throw new BackupCheckException(check.Message);
                    throw new InvalidOperationException("Backup fixture " + stage + " failed (" +
                        cause.GetType().Name + ", 0x" + cause.HResult.ToString("X8") + ")");
                }
            });
        }

        private sealed class BackupCheckException : Exception
        {
            public BackupCheckException(string reason) : base(reason) { }
        }

        private static void CheckBackup(bool condition, string reason)
        {
            if (!condition) throw new BackupCheckException(reason);
        }

        private static BackupFolders CheckBackupHome(string original, string recovery)
        {
            var identity = BackupIdentity.Resolve(original, recovery);
            var folders = identity.Folders;
            folders.RequireOwner();
            string owner = Path.Combine(folders.Home, ".mg-id");
            CheckBackup(folders.Home == Path.Combine(recovery, "稿件", folders.Label + " [" + identity.Key.Substring(0, 10) + "]") &&
                folders.Points == Path.Combine(folders.Home, "操作恢复点") &&
                folders.Manual == Path.Combine(folders.Home, "手动备份") &&
                folders.Timed == Path.Combine(folders.Home, "定时备份") &&
                (File.GetAttributes(owner) & FileAttributes.Hidden) != 0, "missing private backup folder or hidden owner marker");
            return folders;
        }

        private static void CheckBackupFiles(string root, string recovery, IEnumerable<string> expected, string scenario)
        {
            // Registration may survive an interrupted export. No staged file or extra copy may remain.
            bool Metadata(string file)
            {
                string name = Path.GetFileName(file);
                if (name == ".mg-id") return Path.GetDirectoryName(Path.GetDirectoryName(file)) == Path.Combine(recovery, "稿件");
                return Path.GetDirectoryName(file) == Path.Combine(recovery, "Identity") &&
                    (name.StartsWith("p-", StringComparison.Ordinal) || name.StartsWith("f-", StringComparison.Ordinal)) &&
                    name.EndsWith(".xml", StringComparison.Ordinal);
            }
            var files = Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories).Where(file => !Metadata(file));
            CheckBackup(new HashSet<string>(expected, StringComparer.OrdinalIgnoreCase).SetEquals(files),
                scenario + " missing expected output or left unexpected files");
        }

        private static void RunDispatcherOperation(
            Func<System.Threading.Tasks.Task> operation)
        {
            System.Windows.Threading.Dispatcher dispatcher =
                System.Windows.Threading.Dispatcher.CurrentDispatcher;
            var frame = new System.Windows.Threading.DispatcherFrame();
            Exception failure = null;
            dispatcher.BeginInvoke(new Action(async () =>
            {
                try
                {
                    await operation();
                }
                catch (Exception ex)
                {
                    failure = ex;
                }
                finally
                {
                    frame.Continue = false;
                }
            }));
            System.Windows.Threading.Dispatcher.PushFrame(frame);
            if (failure != null)
            {
                throw failure;
            }
        }

        private static void AddSubscriptMarker(
            Word.Document document,
            int start,
            int end,
            string bookmarkName)
        {
            Word.Range range = document.Range(start, end);
            Word.Range digit = document.Range(end - 1, end);
            digit.Font.Subscript = 1;
            document.Bookmarks.Add(bookmarkName, range);
            ShadingManager.ApplyFadedShading(range, "sub");
        }

        private static string BuildCorpus(int targetLength)
        {
            const string unit = "The data is measured from 10-300 K at 5.2x10^12 cm-2; WSe2 and MoS2 are shown in Fig.1. ";
            var builder = new StringBuilder(targetLength + unit.Length);
            while (builder.Length < targetLength)
            {
                builder.Append(unit);
            }
            if (builder.Length > targetLength)
            {
                builder.Length = targetLength;
            }
            return builder.ToString();
        }

        private static List<IssueItem> ScanText(string moduleType, string text)
        {
            DocumentSnapshot snapshot = CreateSnapshot(
                text,
                new SnapshotTextSpan { Start = 0, End = text.Length });
            using (DocumentScanContext.Begin(null, snapshot))
            {
                return DiagnosticModuleRegistry.CreateScanner(moduleType).Scan(null);
            }
        }

        private static DocumentSnapshot CreateSnapshot(string text, params SnapshotTextSpan[] spans)
        {
            return new DocumentSnapshot
            {
                Features = SnapshotFeatures.All,
                ContentStart = 0,
                ContentEnd = text.Length,
                FullText = text,
                Paragraphs = new[] { new ParagraphRange { Start = 0, End = text.Length } },
                ScannableRanges = spans ?? Array.Empty<SnapshotTextSpan>(),
                ProtectedRanges = ProtectedRangeIndex.Empty,
                Italics = FormattingIndex.Empty,
                Subscripts = FormattingIndex.Empty,
                Superscripts = FormattingIndex.Empty,
                OMaths = FormattingIndex.Empty
            };
        }

        private static void AssertTrue(bool condition, string message)
        {
            if (!condition)
            {
                throw new InvalidOperationException(message);
            }
        }

        private static void AssertEqual<T>(T expected, T actual, string message)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
            {
                throw new InvalidOperationException(message + " (expected " + expected + ", actual " + actual + ")");
            }
        }
    }
}

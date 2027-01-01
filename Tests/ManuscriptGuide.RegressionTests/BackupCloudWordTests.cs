using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private const string OneDrivePath = "https://d.docs.live.net/0123456789ABCDEF/Papers/sample.docx";

        private const string SharePointPath = "https://example.sharepoint.com/sites/team/Shared%20Documents/sample.docx";

        private const string OfficeRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

        private const string FlatOpc =
            "<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\">" +
            "<pkg:part pkg:name=\"/_rels/.rels\" pkg:contentType=\"application/vnd.openxmlformats-package.relationships+xml\">" +
            "<pkg:xmlData><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"" + OfficeRelationship + "\" Target=\"word/document.xml\"/>" +
            "</Relationships></pkg:xmlData></pkg:part>" +
            "<pkg:part pkg:name=\"/word/document.xml\" pkg:contentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\">" +
            "<pkg:xmlData><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:body><w:p><w:r><w:t>fixture123</w:t></w:r></w:p></w:body>" +
            "</w:document></pkg:xmlData></pkg:part></pkg:package>";

        private sealed class BackupSource : IBackupSource
        {
            public string FullName { get; set; } = OneDrivePath;
            public string Name { get; set; } = "sample.docx";
            public bool Saved { get; set; } = true;
            public bool ReadOnly { get; set; }
            public bool CanExportDocx { get; set; } = true;
            public string Xml = FlatOpc;
            public int SaveCalls;
            public int ExportCalls;
            public Action OnExport;
            public void Save() { SaveCalls++; Saved = true; }
            public string ExportFlatOpc()
            {
                ExportCalls++;
                OnExport?.Invoke();
                return Xml;
            }
        }

        private static async System.Threading.Tasks.Task TestCloudBackup(string root)
        {
            string recovery = Path.Combine(root, "recovery");
            var created = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var homes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var url in new[] { OneDrivePath, SharePointPath, OneDrivePath.Replace("0123456789ABCDEF", "ABCDEF0123456789") })
            {
                var source = new BackupSource { FullName = url };
                string path = await DocumentBackupService.CreateAsync(source, recovery, System.Threading.CancellationToken.None);
                var folders = CheckBackupHome(url, recovery);
                CheckBackup(source.SaveCalls == 0 && source.ExportCalls == 1, "cloud export must not save the source");
                CheckBackup(Path.IsPathRooted(path) && File.Exists(path) &&
                    Path.GetDirectoryName(path) == folders.Points && homes.Add(folders.Home) &&
                    created.Add(path), "different cloud URLs shared a home or operation point");
                CheckBackup(string.Equals(Path.GetExtension(path), ".docx", StringComparison.OrdinalIgnoreCase),
                    "unexpected cloud backup format");
                using (var package = System.IO.Packaging.Package.Open(path, FileMode.Open, FileAccess.Read))
                {
                    var rel = package.GetRelationshipsByType(OfficeRelationship).Single();
                    var part = System.IO.Packaging.PackUriHelper.ResolvePartUri(rel.SourceUri, rel.TargetUri);
                    CheckBackup(part.OriginalString == "/word/document.xml", "invalid package relationship target");
                    using (var reader = new StreamReader(package.GetPart(part).GetStream(FileMode.Open, FileAccess.Read)))
                        CheckBackup(reader.ReadToEnd().Contains("fixture123"), "document part was not preserved");
                }
                string manual = await DocumentBackupService.CreateAsync(source, recovery, System.Threading.CancellationToken.None,
                    preserveOriginal: true);
                CheckBackup(source.SaveCalls == 0 && source.ExportCalls == 2 && Path.GetDirectoryName(manual) == folders.Manual &&
                    created.Add(manual), "cloud manual backup did not share the manuscript home");
            }
            CheckBackupFiles(root, recovery, created, "cloud export");
        }

        private static async System.Threading.Tasks.Task TestLocalBackup(string root)
        {
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx") };
            var bytes = new byte[] { 0, 255, 17, 2, 128, 0, 99 };
            File.WriteAllBytes(source.FullName, bytes);
            string recovery = Path.Combine(root, "recovery");
            string path = await DocumentBackupService.CreateAsync(source, recovery, System.Threading.CancellationToken.None);
            var folders = CheckBackupHome(source.FullName, recovery);
            string manual = await DocumentBackupService.CreateAsync(source, recovery, System.Threading.CancellationToken.None,
                preserveOriginal: true);
            CheckBackup(source.SaveCalls == 0 && source.ExportCalls == 0, "saved local document was re-exported");
            CheckBackup(Path.GetDirectoryName(path) == folders.Points && Path.GetDirectoryName(manual) == folders.Manual &&
                File.ReadAllBytes(manual).SequenceEqual(bytes), "manual and operation copies in wrong folders");
            CheckBackup(Path.IsPathRooted(path) && File.Exists(path) &&
                !string.Equals(path, source.FullName, StringComparison.OrdinalIgnoreCase) &&
                File.ReadAllBytes(path).SequenceEqual(bytes) && File.ReadAllBytes(source.FullName).SequenceEqual(bytes),
                "local backup was not a separate byte-for-byte copy");
            CheckBackupFiles(root, recovery, new[] { source.FullName, path, manual }, "local copy");
        }

        private static async System.Threading.Tasks.Task ExpectBackupFailure(string root, string scenario, BackupSource source,
            int exports, System.Threading.CancellationToken token = default(System.Threading.CancellationToken))
        {
            bool rejected = false;
            try { await DocumentBackupService.CreateAsync(source, Path.Combine(root, "recovery"), token); }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { rejected = true; }
            catch (Exception) when (!token.IsCancellationRequested) { rejected = true; }
            CheckBackup(rejected, scenario + " did not fail safely");
            CheckBackup(source.SaveCalls == 0 && source.ExportCalls == exports, scenario + " unexpected save/export");
            CheckBackupFiles(root, Path.Combine(root, "recovery"), Array.Empty<string>(), scenario);
        }

        private static async System.Threading.Tasks.Task TestRejectedBackups(string root)
        {
            await ExpectBackupFailure(root, "unsupported document", new BackupSource { CanExportDocx = false }, 0);
            await ExpectBackupFailure(root, "untitled document",
                new BackupSource { FullName = "Document1", Name = "Document1", Saved = false }, 0);
            await ExpectBackupFailure(root, "read-only document", new BackupSource { ReadOnly = true }, 0);
            await ExpectBackupFailure(root, "malformed XML", new BackupSource { Xml = "<broken" }, 1);
            await ExpectBackupFailure(root, "missing main relationship",
                new BackupSource { Xml = FlatOpc.Replace(OfficeRelationship, "urn:unrelated") }, 1);
            await ExpectBackupFailure(root, "macro format", new BackupSource { Name = "sample.docm" }, 0);
            await ExpectBackupFailure(root, "DTD", new BackupSource { Xml = "<!DOCTYPE package>" + FlatOpc }, 1);
            await ExpectBackupFailure(root, "missing body", new BackupSource { Xml = FlatOpc.Replace("w:body", "w:missing") }, 1);
            await ExpectBackupFailure(root, "dangling relationship", new BackupSource { Xml = FlatOpc.Replace("</Relationships>",
                "<Relationship Id=\"rId2\" Type=\"urn:image\" Target=\"word/media/not-found.png\"/></Relationships>") }, 1);
            await ExpectBackupFailure(root, "protected app properties", new BackupSource { Xml = FlatOpc.Replace("</pkg:package>",
                "<pkg:part pkg:name=\"/docProps/app.xml\" pkg:contentType=\"application/xml\"><pkg:xmlData><Properties>" +
                "<DocSecurity>4</DocSecurity></Properties></pkg:xmlData></pkg:part></pkg:package>") }, 1);
            var autoSaved = new BackupSource { Saved = false };
            autoSaved.OnExport = () => autoSaved.Saved = true;
            await ExpectBackupFailure(root, "auto-save changed state", autoSaved, 1);
            await ExpectBackupFailure(root, "pre-cancelled export", new BackupSource(), 0,
                new System.Threading.CancellationToken(true));
            var renamed = new BackupSource();
            renamed.OnExport = () => renamed.FullName = SharePointPath;
            await ExpectBackupFailure(root, "document changed during export", renamed, 1);
            using (var cancellation = new System.Threading.CancellationTokenSource())
            {
                var interrupted = new BackupSource { OnExport = cancellation.Cancel };
                await ExpectBackupFailure(root, "cancelled during export", interrupted, 1, cancellation.Token);
            }
        }

        // Only the address is simulated. Use the production Word adapter for every
        // state check and for the complete WordOpenXML of a real, editable copy.
        private sealed class WordCloudFixture : IBackupSource
        {
            private readonly IBackupSource word;
            public WordCloudFixture(Word.Document doc) { word = new DocumentBackupService.WordSource(doc); }
            public string FullName => OneDrivePath;
            public string Name => word.Name;
            public bool Saved => word.Saved;
            public bool ReadOnly => word.ReadOnly;
            public bool CanExportDocx => word.CanExportDocx;
            public void Save() { throw new BackupCheckException("attempted to save cloud original"); }
            public string ExportFlatOpc() => word.ExportFlatOpc();
        }

        private static async System.Threading.Tasks.Task WordRoundTrip(string root, string input)
        {
            var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            var token = System.Threading.CancellationToken.None;
            try
            {
                word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                string file = Path.Combine(root, "sample.docx");
                if (input == null)
                {
                    doc = word.Documents.Add(Visible: false);
                    doc.Content.Text = string.Concat(Enumerable.Repeat("MoSe₂ and CuInP₂S₆. ", 20)) + "MoSe₂.";
                    doc.SaveAs2(file, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                }
                else
                {
                    File.Copy(input, file);
                    doc = word.Documents.Open(file, ConfirmConversions: false, ReadOnly: false, AddToRecentFiles: false, Visible: false);
                }
                CheckBackup(doc.Saved && !doc.ReadOnly, "copy did not open saved and writable");
                var source = new WordCloudFixture(doc);
                string recovery = Path.Combine(root, "Backups");
                var live = new DocumentBackupService.WordSource(doc);
                string local = await DocumentBackupService.CreateAsync(live, recovery, token, operation: BackupOperation.Repair);
                var folders = CheckBackupHome(file, recovery);
                CheckBackup(Path.GetDirectoryName(local) == folders.Points, "local Word recovery point escaped the test home");
                using (var inputFile = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var copy = File.OpenRead(local))
                using (var digest = System.Security.Cryptography.SHA256.Create())
                    CheckBackup(digest.ComputeHash(inputFile).SequenceEqual(digest.ComputeHash(copy)), "local byte mismatch");
                var scan = await ScannerOrchestrator.ScanAsync(doc, "sub", null, null, token);
                CheckBackup(scan.IsComplete && !scan.WasTruncated, "incomplete subscript scan");
                await ReopenBackup(word, doc, source, recovery, scan.Snapshot);
                if (input == null)
                {
                    var issues = MutationPlan.BuildDescending(scan.Issues).Where(i => i.CanAutoFix).ToList();
                    CheckBackup(issues.Count == 41, "expected 41 auto-fixable items, found " + issues.Count);
                    var tracker = CorrectionTracker.Instance;
                    string before = doc.Content.Text;
                    using (DocumentScanContext.Begin(doc, scan.Snapshot))
                    {
                        foreach (var issue in issues)
                        {
                            var range = DocumentScanContext.CreateRangeFromTextSpan(doc, issue.Start, issue.End - issue.Start, issue.OriginalText);
                            CheckBackup(range != null && tracker.CreateBookmark(doc, issue.IssueId, range, issue.Type) != null, "invalid anchor");
                            var action = typeof(CorrectionActionResolver).GetMethod("Resolve").Invoke(null, new object[] { issue, doc });
                            bool applied = (bool)typeof(CorrectionTracker).GetMethod("ExecuteCorrection").Invoke(tracker,
                                new object[] { doc, issue.IssueId, issue.Type, issue.RecommendFix, action, true });
                            var result = doc.Bookmarks[CorrectionTracker.CreateBookmarkName(issue.IssueId, issue.Type)].Range;
                            CheckBackup(applied && result.Text == issue.RecommendFix, "wrong replacement");
                            for (int i = 0; i < result.Text.Length; ++i)
                                if (char.IsDigit(result.Text[i]))
                                    CheckBackup(doc.Range(result.Start+i, result.Start+i+1).Font.Subscript != 0, "native subscript missing");
                        }
                    }
                    issues.Reverse();
                    foreach (var issue in issues)
                        CheckBackup(tracker.ExecuteUndo(doc, issue.IssueId, issue.Type, true), "undo failed");
                    CheckBackup(doc.Content.Text == before, "undo text mismatch");
                    await ShadingManager.ClearPluginTracesAsync(doc, "all", token);
                    doc.TrackRevisions = true;
                    doc.Range(0, 0).InsertBefore("Pending revision. ");
                    doc.Comments.Add(doc.Range(0, 7), "review");
                    doc.Sections[1].Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "Round-trip header";
                    CheckBackup(!doc.Saved, "expected dirty document");
                    var plan = new TimedBackupPlan(file, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
                    plan.Configure(5, DateTime.UtcNow);
                    CheckBackup(plan.Folder == folders.Timed, "timed backup left the local Word manuscript home");
                    await plan.RunIfDueAsync(live, plan.DueUtc, token);
                    await plan.RunIfDueAsync(live, plan.DueUtc, token);
                    var copies = Directory.GetFiles(plan.Folder, "*.docx");
                    CheckBackup(copies.Length == 1 && !doc.Saved && doc.FullName == file,
                        "timed copy missing, duplicated or saved original: " + plan.Status);
                    var restored = word.Documents.Open(copies[0], ReadOnly: true, AddToRecentFiles: false, Visible: false);
                    try
                    {
                        CheckBackup(restored.Content.Text == doc.Content.Text && restored.Comments.Count == 1 &&
                            restored.Revisions.Count > 0, "timed copy lost unsaved edits, comments or revisions");
                    }
                    finally { restored.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    await ReopenBackup(word, doc, source, recovery);
                    doc.TrackRevisions = false;
                    doc.Protect(Word.WdProtectionType.wdAllowOnlyReading, NoReset: true);
                    CheckBackup(!source.CanExportDocx, "protected document accepted for cloud export");
                }
            }
            catch (BackupCheckException) { throw; }
            catch (Exception e)
            {
                throw new BackupCheckException(e.GetType().Name + " " + e.HResult.ToString("X8") + " " + string.Join(" ", (e.StackTrace ?? "").Split('\n').Take(3)));
            }
            finally
            {
                try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private static string[] MediaDigests(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var package = System.IO.Packaging.Package.Open(stream, FileMode.Open, FileAccess.Read))
            using (var digest = System.Security.Cryptography.SHA256.Create())
                return package.GetParts().Where(part => part.Uri.OriginalString.StartsWith("/word/media/", StringComparison.Ordinal))
                    .Select(part =>
                    {
                        using (var data = part.GetStream(FileMode.Open, FileAccess.Read))
                            return Convert.ToBase64String(digest.ComputeHash(data));
                    }).OrderBy(x => x, StringComparer.Ordinal).ToArray();
        }

        private static async System.Threading.Tasks.Task ReopenBackup(Word.Application word, Word.Document doc,
            IBackupSource source, string recovery, DocumentSnapshot snapshot = null)
        {
            string text = doc.Content.Text, original = doc.FullName;
            bool saved = doc.Saved;
            string[] codes = doc.Fields.Cast<Word.Field>().Select(field => field.Code.Text).ToArray();
            string[] equations = doc.OMaths.Cast<Word.OMath>().Select(math => math.Range.Text).ToArray();
            var watch = Stopwatch.StartNew();
            string backup = await DocumentBackupService.CreateAsync(source, recovery, System.Threading.CancellationToken.None);
            watch.Stop();
            CheckBackup(Path.GetDirectoryName(backup) == CheckBackupHome(source.FullName, recovery).Points,
                "cloud Word recovery point escaped the test home");
            CheckBackup(doc.FullName == original && doc.Saved == saved && doc.Content.Text == text, $"backup changed original: same path={doc.FullName==original}, saved={doc.Saved}, same text={doc.Content.Text==text}");
            if (snapshot != null)
                CheckBackup(DocumentStateManager.IsSnapshotCurrent(doc, snapshot, out string reason), "snapshot stale after export " + reason);
            if (saved)
            {
                var media = MediaDigests(original);
                CheckBackup(media.SequenceEqual(MediaDigests(backup)), "embedded media bytes changed");
                Console.WriteLine("      Identical media digests: " + media.Length);
            }
            Word.Document copy = word.Documents.Open(backup, ConfirmConversions: false, ReadOnly: true,
                AddToRecentFiles: false, Visible: false, OpenAndRepair: false);
            try
            {
                CheckBackup(copy.Content.Text == text, "reopened text mismatch");
                CheckBackup(codes.SequenceEqual(copy.Fields.Cast<Word.Field>().Select(f => f.Code.Text)), "field codes mismatch");
                CheckBackup(equations.SequenceEqual(copy.OMaths.Cast<Word.OMath>().Select(m => m.Range.Text)), "equations mismatch");
                CheckBackup(copy.InlineShapes.Count == doc.InlineShapes.Count && copy.Bookmarks.Count == doc.Bookmarks.Count &&
                    copy.Comments.Count == doc.Comments.Count && copy.Revisions.Count == doc.Revisions.Count, "structure mismatch");
                var primary = Word.WdHeaderFooterIndex.wdHeaderFooterPrimary;
                if (!saved)
                    CheckBackup(copy.Sections[1].Headers[primary].Range.Text == doc.Sections[1].Headers[primary].Range.Text, "header mismatch");
                Console.WriteLine($"      Saved={saved}, backup {watch.ElapsedMilliseconds} ms, text={text.Length}, fields={codes.Length}, math={equations.Length}, inline shapes={doc.InlineShapes.Count}, comments={doc.Comments.Count}, revisions={doc.Revisions.Count}");
            }
            finally { copy.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
        }
    }
}

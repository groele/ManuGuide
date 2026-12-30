using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static int failures;

        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length > 0 && args[0] == TransferExitCommand)
                return RunTransferExitChild(args);
            if (args.Length > 0 && args[0] == "--workspace")
            {
                RunKeywordSearchTests();
                RunSelectionTextCleanupTests();
                RunManuscriptPaneTests();
                RunReviewTests();
                RunReviewIndexTests();
                if (args.Contains("--word"))
                {
                    RunWordTermStatisticsTests();
                    RunSelectionTextCleanupWordTests();
                    RunWordReviewTests();
                }
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--word-format-scan")
            {
                RunFormatCancellationTests();
                Run("Word formatted manuscript scan", TestWordFullScan);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--versions")
            {
                RunManuscriptVersionDiffTests();
                RunManuscriptVersionTests();
                RunGitTransportTests();
                RunHistoryIntegrityTests();
                RunComparisonTests();
                RunVersionPackageTests();
                RunVersionDialogTests();
                if (args.Contains("--word")) RunVersionWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--marker-ownership")
            {
                Run("Word mixed fills, manual colors and cross-module ownership", CheckMarkerOwnership);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--architecture")
            {
                RunArchitectureWordTests();
                RunWordWriteGuardWordTests();
                RunWordContinuousReviewTests();
                RunWordJournalTests();
                RunWordReviewTests();
                return failures == 0 ? 0 : 1;
            }
            // Exercise the complete profile workflow independently of version transport and Word.
            if (args.Length > 0 && args[0] == "--journal-workflow")
            {
                RunJournalFileTests();
                RunJournalRevisionTests();
                RunJournalPreflightTests();
                RunJournalTrialTests();
                RunJournalTrialDialogTests();
                RunPackageRequirementsTests();
                RunConditionalDeclarationTests();
                RunJournalTrialDeltaTests();
                RunSubmissionPlanTests();
                RunJournalSettingsTests();
                RunJournalScriptCompilerTests();
                RunJournalScriptStorageTests();
                RunJournalScriptIntegrationTests();
                RunJournalScriptPaneTests();
                RunSettingsStoreTests();
                RunSettingsRoundTripTests();
                RunPackageAuditTests();
                RunPackageReaderEvidenceTests();
                RunDocxPrivacyTests();
                RunHeaderFooterPrivacyTests();
                RunPackagePrivacyTests();
                RunPackageDialogUsabilityTests();
                RunPackageReferenceCoverageTests();
                RunDocumentEvidenceTests();
                RunPackageTerminologyTests();
                RunSubmissionReadinessTests();
                RunSubmissionIdentityTests();
                RunSubmissionTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--submission")
            {
                RunSubmissionTests();
                if (args.Contains("--word")) RunSubmissionWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--scripts")
            {
                RunJournalScriptCompilerTests();
                RunJournalScriptStorageTests();
                RunJournalScriptIntegrationTests();
                RunJournalScriptPaneTests();
                if (args.Contains("--word")) RunJournalScriptWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--journal")
            {
                RunJournalPaneTests();
                RunWordJournalTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--custom-word")
            {
                RunWordContinuousReviewTests();
                RunWordJournalTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--manuscript-word")
            {
                RunWordSelectionFormattingTests();
                RunWordSamplerTests();
                RunWordPaneTests();
                RunWordCleanupTests();
                RunWordMarkerPerformanceTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--scope-word")
            {
                RunWordScopedReviewTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--review-word")
            {
                RunWordReviewTests();
                RunWordScopedReviewTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--backup")
            {
                RunBackupSafetyTests();
                RunBackupTest("Cloud Word backups export without saving", TestCloudBackup);
                RunBackupTest("Local Word backup preserves original bytes", TestLocalBackup);
                RunBackupTest("Rejected or cancelled backups leave no copies or temporary files", TestRejectedBackups);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--paragraph-word")
            {
                RunParagraphRestoreWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--timeline-word")
            {
                RunBackupTest("Word timeline compares pending edits and recovers earlier DOCX with comments", TestWordTimeline);
                RunBackupTest("Two concurrent Word manuscripts with identical names and content keep separate schedules, pins and cleanup", TestWordTwins);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--backup-word")
            {
                RunBackupTest("Word cloud round-trip and 41 native subscript edits", root => WordRoundTrip(root, null));
                if (args.Length > 1)
                    RunBackupTest("Word manuscript round-trip", root => WordRoundTrip(root, args[1]));
                return failures == 0 ? 0 : 1;
            }
            // Long-running desktop validation may be split across clean STA processes.
            // Keep each block identical to the default run so failures can be replayed.
            if (args.Length > 0 && args[0] == "--version-dialog")
            {
                RunVersionDialogTests();
                return failures == 0 ? 0 : 1;
            }
            bool editing = args.Length > 0 && args[0] == "--editing";
            bool workflow = args.Length > 0 && args[0] == "--workflow";
            if (!editing) RunWorkflowRegression();
            if (!workflow) RunEditingRegression(args);
            Console.WriteLine(failures == 0
                ? "PASS: all regression checks completed."
                : "FAIL: " + failures + " regression check(s) failed.");
            return failures == 0 ? 0 : 1;
        }

        private static void RunWorkflowRegression()
        {
            RunReviewTests();
            RunJournalScannerTests();
            RunJournalFileTests();
            RunJournalRevisionTests();
            RunJournalPreflightTests();
            RunJournalTrialTests();
            RunJournalTrialDialogTests();
            RunPackageRequirementsTests();
            RunConditionalDeclarationTests();
            RunJournalTrialDeltaTests();
            RunSubmissionPlanTests();
            RunPackageAuditTests();
            RunPackageReaderEvidenceTests();
            RunDocxPrivacyTests();
            RunHeaderFooterPrivacyTests();
            RunPackagePrivacyTests();
            RunPackageDialogUsabilityTests();
            RunPackageReferenceCoverageTests();
            RunDocumentEvidenceTests();
            RunPackageTerminologyTests();
            RunManuscriptVersionDiffTests();
            RunManuscriptVersionTests();
            RunGitTransportTests();
            RunHistoryIntegrityTests();
            RunComparisonTests();
            RunVersionPackageTests();
            RunVersionDialogTests();
            RunSubmissionReadinessTests();
            RunSubmissionIdentityTests();
            RunPlatformIntegrationTests();
            RunJournalScriptCompilerTests();
            RunJournalScriptStorageTests();
            RunJournalScriptIntegrationTests();
            RunJournalScriptPaneTests();
            RunSubmissionTests();
            RunJournalSettingsTests();
            RunScannerSpeedTests();
            RunContinuousReviewTests();
            RunJournalPaneTests();
            RunReviewIndexTests();
            RunFormattingProbeTests();
            RunFormatCancellationTests();
            RunDefinitionScanTests();
            RunScopedReviewTests();
            RunSelectionBudgetTests();
            RunFormattingProfileTests();
            RunManuscriptPaneTests();
            RunSettingsRoundTripTests();
        }

        private static void RunEditingRegression(string[] args)
        {
            RunSettingsStoreTests();
            RunDeterministicScanTests();
            RunArchitectureTests();
            RunKeywordSearchTests();
            RunSelectionTextCleanupTests();
            RunWordWriteGuardTests();
            RunSelectionFormattingTests();
            RunConsistencyTests();
            RunManuscriptCleanupTests();
            RunCorrectionTests();
            RunScanSafetyTests();
            RunBackupSafetyTests();
            Run("Protected ranges are skipped without copying", TestProtectedRangeEnumeration);
            Run("All-protected documents do not fall back to full text", TestAllProtectedEnumeration);
            Run("Mutation plan is descending and overlap-safe", TestMutationPlan);
            Run("Subscript conversion remains reversible", TestSubscriptConversion);
            Run("Protected range lookup remains logarithmic and correct", TestProtectedRangeLookup);
            Run("Multi-pattern matcher is linear and bounded", TestMultiPatternMatcher);
            Run("Scanner corpus", TestScannerCorpus);
            Run("Rule recommendations remain safe", TestRuleRecommendations);
            Run("Scientific identifiers and abbreviations", TestScientificLabels);
            RunBackupTest("Cloud Word backups export without saving", TestCloudBackup);
            RunBackupTest("Local Word backup preserves original bytes", TestLocalBackup);
            RunBackupTest("Rejected or cancelled backups leave no copies or temporary files", TestRejectedBackups);
            Run("Shared WPF cancellation controls", TestOperationControls);
            Run("Cancellation during regex enumeration", TestCancellation);
            Run("Formatting interval compaction", TestFormattingIndex);
            Run("Disabled rules omit COM indexes", TestFeatureSelection);
            Run("Explicit bounds for italic review and variables", TestItalicLimits);
            Run("Casing limits report minority overflow only", TestCasingLimits);
            Run("Long numeric near miss", TestNumericRun);
            Run("Large-document bounded benchmark", TestLargeDocumentBenchmark);
            if (args.Any(value => string.Equals(value, "--word", StringComparison.OrdinalIgnoreCase)))
            {
                RunWordReviewTests();
                RunWordScopedReviewTests();
                RunWordTermStatisticsTests();
                RunSelectionTextCleanupWordTests();
                RunWordSelectionFormattingTests();
                RunWordSamplerTests();
                RunWordCleanupTests();
                RunWordMarkerPerformanceTests();
                RunWordPaneTests();
                RunWordContinuousReviewTests();
                RunWordJournalTests();
                RunArchitectureWordTests();
                RunWordWriteGuardWordTests();
                RunJournalScriptWordTests();
                RunSubmissionWordTests();
                RunVersionWordTests();
                RunWordCorrectionTests();
                RunWordScanSafetyTests();
                Run("Word sparse and full format indexes agree", TestSparseFormatting);
                Run("Word formatted manuscript scan", TestWordFullScan);
                Run("Word native-subscript shading cleanup", TestWordShadingCleanup);
                Run("Word native unit exponent formatting", TestWordNativeUnitExponentFormatting);
                Run("Word bookmark batch cleanup remains responsive", TestWordBookmarkBatchCleanup);
            }
        }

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
                    await ShadingManager.ClearPluginTracesAsync(doc, "all", token, false);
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

        private static void TestProtectedRangeEnumeration()
        {
            const string text = "alpha BAD beta";
            DocumentSnapshot snapshot = CreateSnapshot(
                text,
                new SnapshotTextSpan { Start = 0, End = 6 },
                new SnapshotTextSpan { Start = 9, End = text.Length });

            using (DocumentScanContext.Begin(null, snapshot))
            {
                AssertEqual(0, DocumentScanContext.EnumerateMatches(new Regex("BAD"), text).Count(),
                    "protected token was returned");
                AssertEqual(0, DocumentScanContext.EnumerateMatches(new Regex(@"alpha\s+BAD"), text).Count(),
                    "a regex crossed the protected boundary");
                Match beta = DocumentScanContext.EnumerateMatches(new Regex("beta"), text).Single();
                AssertEqual(10, beta.Index, "unprotected offset changed");
            }
        }

        private static void TestAllProtectedEnumeration()
        {
            const string text = "everything protected";
            DocumentSnapshot snapshot = CreateSnapshot(text);
            using (DocumentScanContext.Begin(null, snapshot))
            {
                AssertEqual(0, DocumentScanContext.EnumerateMatches(new Regex("everything"), text).Count(),
                    "empty scannable range incorrectly fell back to the full document");
            }
        }

        private static void TestMutationPlan()
        {
            var issues = new List<IssueItem>
            {
                new IssueItem { Start = 10, End = 20 },
                new IssueItem { Start = 15, End = 25 },
                new IssueItem { Start = 0, End = 5 },
                new IssueItem { Start = 4, End = 4 }
            };

            List<IssueItem> plan = MutationPlan.BuildDescending(issues, out int overlapCount);
            AssertEqual(2, plan.Count, "unexpected mutation count");
            AssertEqual(15, plan[0].Start, "first mutation is not the highest offset");
            AssertEqual(0, plan[1].Start, "second mutation offset is wrong");
            AssertEqual(1, overlapCount, "overlap was not reported");
        }

        private static void TestSubscriptConversion()
        {
            string ascii = SubscriptFormatter.ConvertToAsciiText("WSe₂ and cm⁻²", "unit");
            AssertEqual("WSe2 and cm-2", ascii, "Unicode to ASCII conversion failed");
            AssertEqual("WSe₂", SubscriptFormatter.ConvertToUnicodeSubSup("WSe2", "chemical"),
                "chemical subscript conversion failed");
            AssertEqual("cm⁻²", SubscriptFormatter.ConvertToUnicodeSubSup("cm-2", "unit"),
                "unit superscript conversion failed");
            AssertEqual("x²", SubscriptFormatter.ConvertToUnicodeSubSup("x2", "unit"),
                "positive unit exponent conversion failed");
            AssertEqual("cm⁻⁴", SubscriptFormatter.ConvertToUnicodeSubSup("cm-4", "unit"),
                "multi-value negative exponent conversion failed");
            AssertEqual("cm⁺²", SubscriptFormatter.ConvertToUnicodeSubSup("cm+2", "unit"),
                "positive sign conversion failed");
            AssertEqual("cm⁻⁵", SubscriptFormatter.ConvertToUnicodeSubSup("cm^-5", "unit"),
                "caret exponent conversion failed");
        }

        private static void TestProtectedRangeLookup()
        {
            var ranges = new List<ProtectedTextRange>
            {
                new ProtectedTextRange { Start = 10, End = 20, Source = "field" },
                new ProtectedTextRange { Start = 40, End = 50, Source = "formula" },
                new ProtectedTextRange { Start = 90, End = 100, Source = "reference" }
            };

            AssertTrue(ProtectedRangeService.IntersectsAnyRange(ranges, 5, 11),
                "left-edge overlap was missed");
            AssertTrue(ProtectedRangeService.IntersectsAnyRange(ranges, 45, 46),
                "contained overlap was missed");
            AssertTrue(!ProtectedRangeService.IntersectsAnyRange(ranges, 20, 40),
                "touching half-open boundaries were treated as overlap");
            AssertTrue(!ProtectedRangeService.IntersectsAnyRange(ranges, 60, 70),
                "unprotected interval was rejected");
        }

        private static void TestMultiPatternMatcher()
        {
            MultiPatternTextMatcher matcher = MultiPatternTextMatcher.Build(
                new[] { "alpha", "beta", "ALPHA" },
                caseSensitive: false);
            List<MultiPatternTextMatch> matches = matcher.FindMatches("ALPHA beta alphabet").ToList();
            AssertEqual(3, matches.Count, "case-insensitive matching or term de-duplication failed");
            AssertEqual(0, matches[0].Start, "first match offset changed");
            AssertEqual(6, matches[1].Start, "second match offset changed");
            AssertEqual(11, matches[2].Start, "third match offset changed");
            AssertEqual(2, matcher.FindMatches("alpha alpha alpha", maxMatches: 2).Count(),
                "match budget was not enforced");

            var terms = Enumerable.Range(0, 1000).Select(index => "absent_term_" + index).ToArray();
            string largeText = new string('a', 1000000);
            Stopwatch watch = Stopwatch.StartNew();
            int count = MultiPatternTextMatcher.Build(terms, false).FindMatches(largeText).Count();
            watch.Stop();
            AssertEqual(0, count, "unexpected large-text match");
            AssertTrue(watch.ElapsedMilliseconds < 5000,
                "1,000-pattern/1,000,000-character matching exceeded 5 seconds");
            Console.WriteLine("      multi-pattern 1M chars/1000 terms: " + watch.ElapsedMilliseconds + " ms");
        }

        private static void TestScannerCorpus()
        {
            var settings = new PluginSettings
            {
                DetectExistingItalics = false,
                EnabledRules = DiagnosticRuleRegistry.AllRules.ToDictionary(rule => rule.Key, rule => rule.DefaultEnabled)
            };

            using (SettingsManager.UseReadSnapshot(settings))
            {
                foreach (ScannerTestCase testCase in ScannerTestCorpus.CreateDefaultCases())
                {
                    DocumentSnapshot snapshot = CreateSnapshot(
                        testCase.Text,
                        new SnapshotTextSpan { Start = 0, End = testCase.Text.Length });
                    using (DocumentScanContext.Begin(null, snapshot))
                    {
                        ISpecializedScanner scanner = DiagnosticModuleRegistry.CreateScanner(testCase.ModuleType);
                        List<IssueItem> issues = scanner.Scan(null);
                        var originals = new HashSet<string>(issues.Select(issue => issue.OriginalText), StringComparer.Ordinal);
                        foreach (string expected in testCase.ExpectedMatches)
                        {
                            AssertTrue(originals.Contains(expected), testCase.ModuleType + " missed " + expected);
                        }
                        foreach (string excluded in testCase.ExpectedNonMatches)
                        {
                            AssertTrue(!originals.Contains(excluded), testCase.ModuleType + " incorrectly matched " + excluded);
                        }
                    }
                }
            }
        }

        private static void TestRuleRecommendations()
        {
            var settings = new PluginSettings
            {
                DetectExistingItalics = false,
                EnabledRules = DiagnosticRuleRegistry.AllRules.ToDictionary(rule => rule.Key, rule => rule.DefaultEnabled)
            };

            using (SettingsManager.UseReadSnapshot(settings))
            {
                List<IssueItem> data = ScanText("data", "Correct 5.2 × 10^12; incorrect 5.2x10^{12}.");
                AssertTrue(!data.Any(issue => issue.OriginalText.Contains("×")),
                    "already-correct multiplication sign was re-reported");
                IssueItem scientific = data.Single(issue => issue.OriginalText == "5.2x10^{12}");
                AssertEqual("5.2 × 10^12", scientific.RecommendFix,
                    "scientific exponent recommendation was malformed");
                AssertTrue(!ScanText("data", "Malformed 5.2x10^{12 must stay manual.")
                    .Any(issue => issue.OriginalText.Contains("5.2x10")),
                    "unbalanced scientific exponent produced an unsafe partial fix");

                List<IssueItem> punctuation = ScanText("punc", "English， text and English，text.");
                List<IssueItem> commas = punctuation.Where(issue => issue.OriginalText == "，").ToList();
                AssertEqual(2, commas.Count, "full-width commas were not both detected");
                AssertEqual(",", commas[0].RecommendFix, "existing punctuation spacing was duplicated");
                AssertEqual(", ", commas[1].RecommendFix, "missing punctuation spacing was not restored");

                List<IssueItem> italics = ScanText("ital", "The sample was measured at 300 K, where x is varied.");
                AssertTrue(!italics.Any(issue => issue.OriginalText == "K"),
                    "single-letter unit K was misclassified as a variable");
                AssertTrue(italics.Any(issue => issue.OriginalText == "x"),
                    "real single-letter variable was missed");

                List<IssueItem> dashes = ScanText(
                    "dash",
                    "temperature-dependent and density-functional models include spin-orbit coupling.");
                AssertTrue(!dashes.Any(issue => issue.OriginalText == "temperature-dependent"),
                    "standard hyphenated modifier was changed to an en dash");
                AssertTrue(!dashes.Any(issue => issue.OriginalText == "density-functional"),
                    "density-functional was changed to an en dash");
                AssertTrue(dashes.Any(issue => issue.OriginalText == "spin-orbit"),
                    "configured academic compound was missed");

                List<IssueItem> capitalization = ScanText("cap", "FIG. 2 compares XYZ signals.");
                AssertTrue(!capitalization.Any(issue => issue.OriginalText == "FIG"),
                    "cross-reference abbreviation FIG was treated as undefined");
                AssertTrue(capitalization.Any(issue => issue.OriginalText == "XYZ"),
                    "undefined acronym probe was missed");

                IssueItem manual = IssueMetadataService.Enrich(new IssueItem
                {
                    Type = "cap",
                    Subtype = "UndefinedAcronym"
                });
                AssertTrue(!manual.CanAutoFix, "context-dependent acronym advice remained auto-fixable");
                IssueItem safe = IssueMetadataService.Enrich(new IssueItem
                {
                    Type = "data",
                    Subtype = "ScientificNotation"
                });
                AssertTrue(safe.CanAutoFix, "deterministic scientific-notation fix was blocked");
            }
        }

        private static void TestScientificLabels()
        {
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                var issues = ScanText("data", "Figure 1g, Fig. 2h and ORCID 0000-0003-1234-567X. Mass 1g and 0.7-0.8 nm.");
                AssertTrue(issues.Count == 2 && issues.Any(i => i.OriginalText == "1g" && i.Start > 30) &&
                    issues.Any(i => i.OriginalText == "0.7-0.8"), "identifier or figure label was altered");
                AssertTrue(!ScanText("sub", "PL intensity and PL spectra.").Any(i => i.OriginalText == "PL"), "PL is not a subscript");
                AssertTrue(!ScanText("cap", "We used time-resolved PL (TRPL). TRPL spectra.").Any(i => i.OriginalText == "TRPL"), "defined acronym");
            }
        }

        private static void TestOperationControls()
        {
            var pane = new Manuscript_guide.UI.TaskPaneWPFControl();
            try
            {
                var footer = (System.Windows.Controls.Border)pane.FindName("operationFooter");
                var active = (System.Windows.Controls.Grid)pane.FindName("panelActiveScan");
                var cancel = (System.Windows.Controls.Button)pane.FindName("btnCancelOperation");
                AssertTrue(footer.IsAncestorOf(cancel) && !active.IsAncestorOf(cancel), "cancel only visible in scan panel");
                AssertEqual(2, System.Windows.Controls.Grid.GetRow(footer), "footer row");
                AssertEqual(3, ((System.Windows.Controls.Grid)pane.Content).RowDefinitions.Count, "footer overlaps content");
            }
            finally { pane.Shutdown(); }
        }

        private static void TestCancellation()
        {
            const string text = "A12345 B12345";
            using (var source = new System.Threading.CancellationTokenSource())
            using (DocumentScanContext.Begin(null, CreateSnapshot(text,
                new SnapshotTextSpan { Start = 0, End = text.Length }), source.Token))
            {
                var regex = new Regex(@"(?<!\d)\d{2}");
                AssertEqual(2, DocumentScanContext.EnumerateMatches(regex, text).Count(), "lookbehind lost");
                var matches = DocumentScanContext.EnumerateMatches(regex, text).GetEnumerator();
                AssertTrue(matches.MoveNext(), "fixture");
                source.Cancel();
                try { matches.MoveNext(); }
                catch (OperationCanceledException) { return; }
                throw new InvalidOperationException("cancel was ignored");
            }
        }

        private static void TestFormattingIndex()
        {
            var index = new FormattingIndex();
            for (int i = 20000; i >= 0; i--)
            {
                index.AddRange(i * 4, i * 4 + 2);
                index.AddRange(i * 4 + 1, i * 4 + 3);
            }
            index.SortAndMerge();
            AssertEqual(20001, index.Ranges.Count, "disjoint runs");
            AssertTrue(index.IsSpanFullyCovered(4, 7) && !index.HasAnyFormatting(7, 8), "wrong interval boundaries");
        }

        private static void TestFeatureSelection()
        {
            var settings = new PluginSettings { UseNativeSubscript = false };
            foreach (var rule in DiagnosticRuleRegistry.GetRulesForModule("ital"))
                settings.EnabledRules[rule.Key] = false;
            settings.EnabledRules["sub.descriptive_subscript"] = false;
            using (SettingsManager.UseReadSnapshot(settings))
            {
                AssertEqual(SnapshotFeatures.StandardText, DiagnosticModuleRegistry.GetRequiredSnapshotFeatures("all"), "unneeded formatting");
                settings.EnabledRules["sub.descriptive_subscript"] = true;
                AssertTrue(DiagnosticModuleRegistry.GetRequiredSnapshotFeatures("sub").HasFlag(SnapshotFeatures.Italics | SnapshotFeatures.Subscripts), "required formatting lost");
            }
        }

        private static void TestNumericRun()
        {
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                var watch = Stopwatch.StartNew();
                var oversized = IssueMetadataService.Enrich(new IssueItem
                    { Type = "data", Subtype = "ValueUnitSpacing", OriginalText = new string('1', 600) });
                AssertTrue(!oversized.CanAutoFix, "oversized token was eligible for Word writes");
                var issues = ScanText("data", new string('7', 12000) + " text 5.2x10^12");
                Console.WriteLine("      12k digits: " + watch.ElapsedMilliseconds + " ms");
                AssertTrue(issues.Any(i => i.OriginalText == "5.2x10^12"), "lost scientific notation");
                AssertTrue(watch.ElapsedMilliseconds < 750, "long numeric backtracking");
            }
        }

        private static void TestCasingLimits()
        {
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                AssertTrue(!SettingsManager.IsRuleEnabled("global", "recover_orphan_shading"), "orphan cleanup must be opt-in");
                foreach (var item in new[] { (1500, 501, 500, 1), (1500, 500, 500, 0), (600, 501, 0, 0) })
                {
                    string text = "Lead " + string.Concat(Enumerable.Repeat("alpha ", item.Item1)) +
                        string.Concat(Enumerable.Repeat("Alpha ", item.Item2));
                    var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                    using (var ctx = DocumentScanContext.Begin(null, snapshot))
                    {
                        var issues = DiagnosticModuleRegistry.CreateScanner("cap").Scan(null);
                        AssertEqual(item.Item3, issues.Count(i => i.Subtype == "CasingInconsistency"), "case minority");
                        AssertEqual(item.Item4, ctx.SuppressedIssueCount, "silent or excess suppression");
                        AssertEqual(item.Item4, DocumentScanContext.GetStatsSnapshot("cap").ResultBudgetSkipCount, "budget stats");
                    }
                }
            }
        }

        private static void TestItalicLimits()
        {
            string text = string.Concat(Enumerable.Repeat("where x = 2. ", 305));
            var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
            var settings = new PluginSettings();
            using (SettingsManager.UseReadSnapshot(settings))
            using (var ctx = DocumentScanContext.Begin(null, snapshot))
            {
                var issues = new ItalicsScanner().Scan(null);
                AssertEqual(300, issues.Count, "variable limit");
                AssertEqual(5, ctx.SuppressedIssueCount, "silent variable loss");
            }
            settings.EnabledRules["ital.existing_italics_review"] = true;
            settings.EnabledRules["ital.variable_italic"] = false;
            snapshot.Italics = new FormattingIndex();
            for (int i = 0; i < 152; i++) snapshot.Italics.AddRange(i * 13 + 5, i * 13 + 8);
            snapshot.Italics.SortAndMerge();
            using (SettingsManager.UseReadSnapshot(settings))
            using (var ctx = DocumentScanContext.Begin(null, snapshot))
            {
                var issues = new ItalicsScanner().Scan(null);
                AssertTrue(issues.All(i => i.OriginalText == "x" && text.Substring(i.Start, i.End - i.Start) == "x"), "whitespace anchor");
                AssertEqual(150, issues.Count, "existing italic limit");
                AssertEqual(2, ctx.SuppressedIssueCount, "silent italic loss");
            }
        }

        private static string Key(IssueItem i) =>
            string.Join("|", i.Type, i.Subtype, i.Start, i.End, i.OriginalText, i.RecommendFix);

        private sealed class BatchProbe : IProgress<IReadOnlyList<IssueItem>>
        {
            public readonly List<string> Types = new List<string>();
            public Action OnFirstBatch { get; set; }

            public void Report(IReadOnlyList<IssueItem> value)
            {
                bool first;
                lock (Types)
                {
                    first = Types.Count == 0 && value.Count != 0;
                    Types.AddRange(value.Select(i => i.Type));
                }
                // This callback runs on a rule worker. It must never touch Word.
                if (first) OnFirstBatch?.Invoke();
            }
        }

        private sealed class StageProbe : IProgress<int>
        {
            public Action BeforeValidation { get; set; }
            public bool Completed { get; private set; }

            public void Report(int value)
            {
                // Synchronous delivery makes the edit deterministic, even on a fast PC.
                if (value == 95) BeforeValidation?.Invoke();
                if (value == 100) Completed = true;
            }
        }

        private static void TestSparseFormatting()
        {
            var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            try
            {
                doc = word.Documents.Add();
                const string text = "MoS2 Al12O3 and SiO2 at 300K in situ, where x = sin(y) and Vth = 4. ";
                doc.Content.Text = text;
                doc.Content.Font.Italic = 0;
                doc.Content.Font.Subscript = 0;
                int a = text.IndexOf("Al12", StringComparison.Ordinal);
                doc.Range(3, 4).Font.Subscript = 1;
                doc.Range(a + 2, a + 3).Font.Subscript = 1;
                doc.Range(a + 5, a + 6).Font.Subscript = 1;
                int v = text.IndexOf("Vth", StringComparison.Ordinal);
                doc.Range(v + 1, v + 3).Font.Subscript = 1;
                doc.Range(v + 2, v + 3).Font.Italic = 1;
                foreach (var token in new[] { "in situ", "sin", "x" })
                {
                    int from = text.IndexOf(token, StringComparison.Ordinal);
                    doc.Range(from, from + token.Length).Font.Italic = 1;
                }
                RunDispatcherOperation(async () =>
                {
                    var settings = new PluginSettings();
                    var ct = System.Threading.CancellationToken.None;
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        string original = doc.Content.Text;
                        using (var source = new System.Threading.CancellationTokenSource())
                        {
                            var first = new BatchProbe { OnFirstBatch = source.Cancel };
                            var stages = new StageProbe();
                            bool cancelled = false;
                            try
                            {
                                await ScannerOrchestrator.ScanAsync(doc, "all", stages, first, source.Token);
                            }
                            catch (OperationCanceledException) when (source.IsCancellationRequested)
                            {
                                cancelled = true;
                            }
                            AssertTrue(cancelled && !stages.Completed && first.Types.Count > 0,
                                "first text batch did not cancel the scan before completion");
                            AssertTrue(!first.Types.Any(t => t == "sub" || t == "ital"),
                                "formatting results escaped after first-batch cancellation");
                            AssertEqual(original, doc.Content.Text, "cancelled scan edited the document");
                        }
                        var probe = new BatchProbe();
                        var r = await ScannerOrchestrator.ScanAsync(doc, "all", null, probe, ct);
                        AssertTrue(!r.UsedSnapshotCache && !r.UsedResultCache && !r.WasTruncated,
                            "cancelled scan left a reusable partial result");
                        AssertTrue(r.IsComplete && r.Snapshot.FormattingScope == "all" && r.Snapshot.FormattingQueryCount > 0,
                            "failed to use sparse index " + string.Join(", ", r.Warnings));
                        var full = await DocumentSnapshotBuilder.BuildAsync(doc,
                            DiagnosticModuleRegistry.GetRequiredSnapshotFeatures("all"), null, ct);
                        AssertTrue(full.IsComplete && full.FormattingScope == null, "full index unavailable");
                        using (DocumentScanContext.Begin(null, full))
                        {
                            var expected = DiagnosticModuleRegistry.FullScanModules
                                .SelectMany(m => m.CreateScanner().Scan(null)).Select(Key).OrderBy(k => k).ToList();
                            AssertTrue(expected.SequenceEqual(r.Issues.Select(Key).OrderBy(k => k)), "sparse vs full results");
                        }
                        AssertTrue(r.Issues.Any(i => i.OriginalText == "Al12O3") &&
                            !r.Issues.Any(i => i.OriginalText == "MoS2" || i.OriginalText == "x") &&
                            r.Issues.Any(i => i.OriginalText == "sin"), "mixed format detection");
                        AssertTrue(probe.Types.Count == r.Issues.Count && probe.Types.IndexOf("data") >= 0 &&
                            probe.Types.IndexOf("data") < probe.Types.IndexOf("sub"), "missing or late text batch");
                        settings.EnabledRules["ital.existing_italics_review"] = true;
                        var review = await ScannerOrchestrator.ScanAsync(doc, "ital", null, null, ct);
                        AssertTrue(review.IsComplete && review.Snapshot.FormattingScope == null &&
                            review.Issues.Any(i => i.Subtype == "ExistingItalicReview"), "review needs full italic index");
                        settings.EnabledRules["ital.existing_italics_review"] = false;
                        int owner = Environment.CurrentManagedThreadId;
                        int digit = text.IndexOf("300K", StringComparison.Ordinal) + 2;
                        var edit = new StageProbe
                        {
                            BeforeValidation = () =>
                            {
                                AssertEqual(owner, Environment.CurrentManagedThreadId, "Word edit off STA");
                                doc.Range(digit, digit + 1).Text = "1";
                            }
                        };
                        var stale = await ScannerOrchestrator.ScanAsync(doc, "all", edit, null, ct);
                        AssertTrue(!stale.IsComplete && stale.Warnings.Count > 0 &&
                            stale.Snapshot.SourceText == original && doc.Content.Text == original.Replace("300K", "301K"),
                            "same-length edit was not detected before publishing results");
                        var refreshed = await ScannerOrchestrator.ScanAsync(doc, "all", null, null, ct);
                        AssertTrue(refreshed.IsComplete && !refreshed.UsedResultCache &&
                            refreshed.Issues.Any(i => i.OriginalText == "301K") &&
                            !refreshed.Issues.Any(i => i.OriginalText == "300K"), "stale results survived rescan");
                        Console.WriteLine($"      {r.Snapshot.FormattingQueryCount} targeted ranges, {r.Issues.Count} findings match full scan");
                        Console.WriteLine("      First-batch cancellation and same-length edit both recovered");
                    }
                });
            }
            finally
            {
                try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private static void RunFormatCancellationTests()
        {
            Run("A slow mixed font query yields to queued cancellation before Word Find", () => TestFormatCancel(true));
            Run("Cancellation inside Word Find stops before reading match coordinates", () => TestFormatCancel(false));
        }

        private static void TestFormatCancel(bool queued)
        {
            RunDispatcherOperation(async () =>
            {
                var snapshot = CreateSnapshot("abc", new SnapshotTextSpan { End = 3 });
                int findRequests = 0, bounds = 0;
                bool cancelled = false;
                var timing = new WordScanTimings();
                using (var cancel = new System.Threading.CancellationTokenSource())
                {
                    var font = new FontProbeProxy(typeof(Word.Font), call =>
                    {
                        if (call.MethodName == "set_Italic") return null;
                        if (call.MethodName != "get_Italic") throw new InvalidOperationException("unexpected font call");
                        if (queued)
                        {
                            System.Threading.Thread.Sleep(45); // exceed the 32 ms slice in one simulated COM call
                            System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(
                                System.Windows.Threading.DispatcherPriority.Input, new Action(cancel.Cancel));
                        }
                        return 9999999;
                    }).GetTransparentProxy();
                    var find = new FontProbeProxy(typeof(Word.Find), call =>
                    {
                        if (call.MethodName == "get_Font") return font;
                        if (call.MethodName == "Execute") { cancel.Cancel(); return true; }
                        return null;
                    }).GetTransparentProxy();
                    var range = new FontProbeProxy(typeof(Word.Range), call =>
                    {
                        if (call.MethodName == "get_Font") return font;
                        if (call.MethodName == "get_Find") { findRequests++; return find; }
                        bounds++;
                        return 0;
                    }).GetTransparentProxy();
                    var doc = (Word.Document)new FontProbeProxy(typeof(Word.Document), call => range).GetTransparentProxy();
                    try
                    {
                        await DocumentSnapshotBuilder.CompleteFormattingAsync(doc, snapshot, SnapshotFeatures.Italics,
                            null, null, cancel.Token, timing);
                    }
                    catch (OperationCanceledException) { cancelled = true; }
                    timing.Mark(WordScanTimings.Stage.None);
                }
                AssertTrue(cancelled && bounds == 0 && findRequests == (queued ? 0 : 1) &&
                    timing.Calls(WordScanTimings.Stage.FontValue) == 1 &&
                    timing.Calls(WordScanTimings.Stage.FindExecute) == (queued ? 0 : 1) &&
                    (!queued || timing.Calls(WordScanTimings.Stage.Dispatcher) > 0), timing.Summary());
            });
        }

        private static void TestWordFullScan()
        {
            var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            try
            {
                doc = word.Documents.Add();
                const string line = "The MoS2 sample at 300K shows a signal. \r";
                doc.Content.Text = string.Concat(Enumerable.Repeat(line, 1000));
                for (int i = 0; i < 200; i++)
                {
                    int start = i * 5 * line.Length;
                    doc.Range(start + 4, start + 7).Font.Italic = 1;
                    doc.Range(start + 7, start + 8).Font.Subscript = 1;
                }
                doc.Bookmarks.Add("mg_sub_keep", doc.Range(4, 8));
                string before = doc.Content.Text;
                var timing = new WordScanTimings();
                var watch = Stopwatch.StartNew();
                long last = 0, maxGap = 0, gapStart = 0;
                void SampleGap()
                {
                    long now = watch.ElapsedMilliseconds;
                    if (now - last > maxGap) { maxGap = now - last; gapStart = last; }
                    last = now;
                }
                int beats = 0;
                var timer = new System.Windows.Threading.DispatcherTimer(System.Windows.Threading.DispatcherPriority.Input)
                    { Interval = TimeSpan.FromMilliseconds(25) };
                timer.Tick += (s, e) => { SampleGap(); beats++; };
                ScanResult result = null;
                timing.Mark(WordScanTimings.Stage.Dispatcher);
                timer.Start();
                try
                {
                    RunDispatcherOperation(async () =>
                    {
                        result = await ScannerOrchestrator.ScanCoreAsync(doc, "all", null, null,
                            System.Threading.CancellationToken.None, null, timing);
                    });
                }
                finally
                {
                    timer.Stop();
                    SampleGap();
                    timing.Mark(WordScanTimings.Stage.None);
                    watch.Stop();
                    Console.WriteLine($"      Word scan phases gap={gapStart}..{gapStart + maxGap}ms (calls/max_ms@start_ms) {timing.Summary()}");
                }
                Console.WriteLine($"      Word {before.Length} chars, 400 runs: {watch.ElapsedMilliseconds} ms, {beats} UI ticks, max gap {maxGap} ms, italic {result.Snapshot.Italics.Ranges.Count}, sub {result.Snapshot.Subscripts.Ranges.Count}");
                AssertTrue(result.IsComplete, string.Join("; ", result.Warnings.Concat(result.FailedModules)));
                AssertTrue(result.Snapshot.FormattingScope == null, "dense manuscript should use full sweep");
                AssertTrue(result.WasTruncated && result.SuppressedIssueCount > 0, "dense result unexpectedly unbounded");
                AssertEqual(200, result.Snapshot.Italics.Ranges.Count, "italic runs");
                AssertEqual(200, result.Snapshot.Subscripts.Ranges.Count, "subscript runs");
                AssertEqual(before, doc.Content.Text, "scan modified text");
                AssertTrue(doc.Bookmarks.Exists("mg_sub_keep"), "review bookmark was lost");
                using (var source = new System.Threading.CancellationTokenSource())
                {
                    bool cancelled = false;
                    var cancel = new System.Windows.Threading.DispatcherTimer(System.Windows.Threading.DispatcherPriority.Input)
                        { Interval = TimeSpan.FromMilliseconds(80) };
                    cancel.Tick += (sender, args) => { cancel.Stop(); source.Cancel(); };
                    cancel.Start();
                    try { RunDispatcherOperation(() => ScannerOrchestrator.ScanAsync(doc, "all", null, null, source.Token)); }
                    catch (OperationCanceledException) { cancelled = true; }
                    finally { cancel.Stop(); }
                    AssertTrue(cancelled, "cancel during Word scan ignored");
                }
                string id = Guid.NewGuid().ToString();
                var tracker = CorrectionTracker.Instance;
                int target = line.IndexOf("300K", StringComparison.Ordinal);
                tracker.CreateBookmark(doc, id, doc.Range(target, target + 4), "data", true);
                AssertTrue(tracker.ExecuteTextCorrection(doc, id, "data", "300 K"), "apply");
                AssertEqual("300 K", doc.Bookmarks[CorrectionTracker.CreateBookmarkName(id, "data")].Range.Text, "anchor");
                AssertTrue(tracker.ExecuteUndo(doc, id, "data", true), "undo");
                AssertEqual(before, doc.Content.Text, "undo changed text");
                doc.Content.Text = "Al12O3";
                SubscriptFormatter.ApplyCorrection(doc, doc.Range(0, 6), "Al12O3", "chemical", true);
                AssertTrue(doc.Range(2, 4).Font.Subscript != 0 && doc.Range(4, 5).Font.Subscript == 0 &&
                    doc.Range(5, 6).Font.Subscript != 0, "chemical format runs");
                doc.Content.Text = "Start  end 300K";
                var field = doc.Fields.Add(doc.Range(6, 6), Word.WdFieldType.wdFieldAddin, "ZOTERO_ITEM CSL_CITATION test", false);
                field.Result.Text = "[1]";
                ScanResult fieldScan = null;
                RunDispatcherOperation(async () =>
                {
                    fieldScan = await ScannerOrchestrator.ScanAsync(doc, "data", null, null, System.Threading.CancellationToken.None);
                });
                AssertTrue(fieldScan.IsComplete && fieldScan.Snapshot.ProtectedRanges.Intersects(field.Code.Start, field.Code.End),
                    "citation field not protected");
                var unit = fieldScan.Issues.FirstOrDefault(i => i.OriginalText == "300K");
                AssertTrue(unit != null && doc.Range(unit.Start, unit.End).Text == "300K", "post-citation coordinates");
                AssertEqual(doc.Content.End, fieldScan.Snapshot.FullText.Length, "field snapshot coordinates");
                doc.Content.Text = "Start \rAfter 402K";
                var table = doc.Tables.Add(doc.Range(6, 6), 2, 2);
                table.Cell(1, 1).Range.Text = "300K";
                table.Cell(2, 2).Range.Text = "301K";
                RunDispatcherOperation(async () =>
                {
                    fieldScan = await ScannerOrchestrator.ScanAsync(doc, "data", null, null, System.Threading.CancellationToken.None);
                });
                AssertTrue(fieldScan.IsComplete && fieldScan.Issues.Count == 3 &&
                    fieldScan.Issues.All(i => doc.Range(i.Start, i.End).Text == i.OriginalText), "table coordinates");
                Console.WriteLine($"      Table fixture: text length {doc.Content.Text.Length}, Word length {doc.Content.End}, verified {fieldScan.Issues.Count} ranges");
                AssertTrue(beats > 0 && maxGap < 1500, "dispatcher stalled during formatted scan");
            }
            finally
            {
                try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private static void TestLargeDocumentBenchmark()
        {
            int[] sizes = { 50000, 250000, 1000000 };
            long previousElapsed = 0;
            foreach (int size in sizes)
            {
                string text = BuildCorpus(size);
                DocumentSnapshot snapshot = CreateSnapshot(
                    text,
                    new SnapshotTextSpan { Start = 0, End = text.Length });
                Stopwatch watch = Stopwatch.StartNew();
                int issueCount;
                int suppressed;
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                using (DocumentScanContext context = DocumentScanContext.Begin(null, snapshot))
                {
                    issueCount = DiagnosticModuleRegistry.FullScanModules
                        .SelectMany(module => module.CreateScanner().Scan(null))
                        .Count();
                    suppressed = context.SuppressedIssueCount;
                }
                watch.Stop();
                previousElapsed = watch.ElapsedMilliseconds;
                AssertTrue(issueCount <= 5000, "result budget was exceeded");
                Console.WriteLine("      " + size + " chars: " + previousElapsed + " ms, " +
                    issueCount + " issues, " + suppressed + " suppressed");
            }

            AssertTrue(previousElapsed < 15000,
                "1,000,000-character scan exceeded the 15 s regression ceiling");
        }

        private static void TestWordShadingCleanup()
        {
            Word.Application word = null;
            Word.Document document = null;
            try
            {
                word = new Word.Application
                {
                    Visible = false,
                    DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
                };
                document = word.Documents.Add();
                document.Content.Text = "WSe2 and MoS2";

                AddSubscriptMarker(document, 0, 4, "mg_sub_" + Guid.NewGuid().ToString("N"));
                AddSubscriptMarker(document, 9, 13, "mg_sub_" + Guid.NewGuid().ToString("N"));
                AssertEqual(2, document.Bookmarks.Count, "failed to create plugin bookmarks");

                ShadingManager.ClearPluginTraces(document, "all");
                AssertEqual(0, document.Bookmarks.Count, "plugin bookmark remained after cleanup");

                for (int i = 1; i <= document.Content.Characters.Count; i++)
                {
                    Word.Range character = document.Content.Characters[i];
                    int background = (int)character.Shading.BackgroundPatternColor;
                    AssertTrue(
                        background == (int)Word.WdColor.wdColorAutomatic || background == 0,
                        "character " + i + " retained shading color " + background);
                    AssertEqual(
                        Word.WdColorIndex.wdNoHighlight,
                        character.HighlightColorIndex,
                        "character " + i + " retained highlight");
                }

                // A single orphan on the last of 6,001 identical tokens used
                // to be missed after probing the first 5,000 unrelated matches.
                document.Content.Text = string.Concat(Enumerable.Repeat("x ", 6001));
                var last = document.Range(12000, 12001);
                ShadingManager.ApplyActiveShading(last, "sub", true);
                document.Range(0, 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                var clock = Stopwatch.StartNew();
                RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(
                    document, "sub", System.Threading.CancellationToken.None, true));
                AssertEqual(Word.WdColor.wdColorAutomatic, last.Shading.BackgroundPatternColor, "last marker survived");
                AssertEqual(Word.WdColor.wdColorRed, document.Range(0, 1).Shading.BackgroundPatternColor, "user fill lost");
                Console.WriteLine($"      One orphan among 6001 repeated tokens: {clock.ElapsedMilliseconds} ms");
                document.Range(0, 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;

                // Simulate legacy/interrupted builds where Word has removed the
                // plugin bookmark but the colored runs remain in the document.
                document.Content.Text = "WSe2 and MoS2 WSe2";
                ShadingManager.ApplyActiveShading(document.Range(0, 4), "sub", true);
                ShadingManager.ApplyActiveShading(document.Range(9, 13), "sub", true);
                ShadingManager.ApplyActiveShading(document.Range(14, 18), "sub", true);
                AssertEqual(0, document.Bookmarks.Count,
                    "orphan shading fixture unexpectedly created bookmarks");
                RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(
                    document,
                    "all",
                    System.Threading.CancellationToken.None,
                    recoverOrphanShading: true));

                for (int i = 1; i <= document.Content.Characters.Count; i++)
                {
                    int background = (int)document.Content.Characters[i].Shading.BackgroundPatternColor;
                    AssertTrue(
                        background == (int)Word.WdColor.wdColorAutomatic || background == 0,
                        "orphan character " + i + " retained shading color " + background);
                }
            }
            finally
            {
                if (document != null)
                {
                    try { document.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (word != null)
                {
                    try { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (document != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(document); } catch { }
                }
                if (word != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(word); } catch { }
                }
            }
        }

        private static void TestWordNativeUnitExponentFormatting()
        {
            Word.Application word = null;
            Word.Document document = null;
            try
            {
                word = new Word.Application
                {
                    Visible = false,
                    DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
                };
                document = word.Documents.Add();
                document.Content.Text = "cm+2";
                Word.Range range = document.Range(0, 4);
                SubscriptFormatter.ApplyCorrection(document, range, "cm+2", "unit", true);

                AssertEqual(0, document.Range(0, 2).Font.Superscript,
                    "unit prefix was incorrectly superscripted");
                AssertTrue(document.Range(2, 3).Font.Superscript != 0,
                    "positive exponent sign was not superscripted");
                AssertTrue(document.Range(3, 4).Font.Superscript != 0,
                    "positive exponent digit was not superscripted");
            }
            finally
            {
                if (document != null)
                {
                    try { document.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (word != null)
                {
                    try { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (document != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(document); } catch { }
                }
                if (word != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(word); } catch { }
                }
            }
        }

        private static void TestWordBookmarkBatchCleanup()
        {
            Word.Application word = null;
            Word.Document document = null;
            try
            {
                word = new Word.Application
                {
                    Visible = false,
                    DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
                };
                document = word.Documents.Add();
                document.Content.Text = new string('x', 6000);
                const int markerCount = 300;
                for (int i = 0; i < markerCount; i++)
                {
                    int start = i * 10;
                    Word.Range range = document.Range(start, start + 1);
                    document.Bookmarks.Add("mg_sub_" + Guid.NewGuid().ToString("N"), range);
                    ShadingManager.ApplyActiveShading(range, "sub", true);
                }
                document.Range(0, 1).HighlightColorIndex = Word.WdColorIndex.wdYellow;
                AssertEqual(markerCount, document.Bookmarks.Count,
                    "failed to create the batch-cleanup fixture");

                int dispatcherHeartbeats = 0;
                var heartbeat = new System.Windows.Threading.DispatcherTimer(
                    System.Windows.Threading.DispatcherPriority.Input)
                {
                    Interval = TimeSpan.FromMilliseconds(25)
                };
                heartbeat.Tick += (sender, args) => dispatcherHeartbeats++;
                heartbeat.Start();
                Stopwatch watch = Stopwatch.StartNew();
                RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(
                    document,
                    "sub",
                    System.Threading.CancellationToken.None,
                    recoverOrphanShading: false));
                watch.Stop();
                heartbeat.Stop();

                AssertEqual(Word.WdColorIndex.wdYellow, document.Range(0, 1).HighlightColorIndex, "manual highlight was lost");
                AssertEqual(0, document.Bookmarks.Count,
                    "batch cleanup left plugin bookmarks behind");
                Console.WriteLine("      Word cleanup 300 bookmarks: " + watch.ElapsedMilliseconds +
                    " ms, UI heartbeats " + dispatcherHeartbeats);
                AssertTrue(dispatcherHeartbeats >= 3,
                    "batch cleanup did not return control to the Word/WPF dispatcher");
                AssertTrue(watch.ElapsedMilliseconds < 60000,
                    "300-bookmark cleanup exceeded 60 seconds");
            }
            finally
            {
                if (document != null)
                {
                    try { document.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (word != null)
                {
                    try { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (document != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(document); } catch { }
                }
                if (word != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(word); } catch { }
                }
            }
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

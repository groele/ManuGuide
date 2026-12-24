using System;
using System.IO;
using System.Linq;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunScanSafetyTests()
        {
            Run("Scan settings keys preserve field boundaries", () =>
            {
                var first = new PluginSettings { WhitelistCasing = "a;WhitelistAcronyms=b", WhitelistAcronyms = "c" };
                var second = new PluginSettings { WhitelistCasing = "a", WhitelistAcronyms = "b;WhitelistAcronyms=c" };
                AssertTrue(DocumentStateManager.ComputeSettingsHash(first) != DocumentStateManager.ComputeSettingsHash(second),
                    "whitelist field boundaries lost");
                first.EnabledRules["sub.element_formula_subscript"] = true;
                first.EnabledRules["ital.variable_italic"] = false;
                second.WhitelistCasing = first.WhitelistCasing;
                second.WhitelistAcronyms = first.WhitelistAcronyms;
                second.EnabledRules["ital.variable_italic"] = false;
                second.EnabledRules["sub.element_formula_subscript"] = true;
                AssertEqual(DocumentStateManager.ComputeSettingsHash(first), DocumentStateManager.ComputeSettingsHash(second),
                    "rule order changed cache key");
            });
            Run("Adjacent chemical digits use one formatting query", () =>
            {
                // In a single partition 45 digit candidates exceed the 36-query
                // threshold, but the 30 actual Word ranges stay below it.
                string text = string.Concat(Enumerable.Repeat("Al12O3 ", 15));
                var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var plan = FormattingQueryPlan.Create(snapshot, "sub", CancellationToken.None);
                    AssertTrue(!plan.FullIndex && plan.Subscripts.Count == 30, "premature full format sweep");
                    AssertTrue(plan.Subscripts.All(s => text.Substring(s.Start, s.End - s.Start).All(char.IsDigit)),
                        "merged a non-digit gap");
                }
            });
        }

        private static void RunWordScanSafetyTests()
        {
            RunBackupTest("Word scan ownership, invalidation and module reuse", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                Word.Document other = null;
                try
                {
                    const string text = "A sample of MoS2 at 300K, where x = sin(y).";
                    doc = word.Documents.Add(Visible: false);
                    doc.Content.Text = text;
                    doc.Content.Font.Subscript = 0;
                    other = word.Documents.Add(Visible: false);
                    other.Content.Text = text;
                    var token = CancellationToken.None;
                    var settings = new PluginSettings();
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        var initial = await ScannerOrchestrator.ScanAsync(doc, "data", null, null, token);
                        CheckBackup(initial.IsComplete && doc.Content.Text == other.Content.Text &&
                            !DocumentStateManager.IsSnapshotCurrent(other, initial.Snapshot, out _),
                            "different Word documents with identical text shared a scan");

                        doc.SaveAs2(Path.Combine(root, "scans.docx"), Word.WdSaveFormat.wdFormatXMLDocument,
                            AddToRecentFiles: false);
                        var stages = new StageProbe { BeforeValidation = () => DocumentStateManager.InvalidateDocument(doc) };
                        var invalid = await ScannerOrchestrator.ScanAsync(doc, "sub", stages, null, token);
                        CheckBackup(!invalid.IsComplete && invalid.Warnings.Count != 0,
                            "invalidation inside a scan was ignored");
                        var sub = await ScannerOrchestrator.ScanAsync(doc, "sub", null, null, token);
                        CheckBackup(sub.IsComplete && !sub.UsedSnapshotCache && sub.Issues.Count > 0,
                            "invalidated scan was republished");
                        var ital = await ScannerOrchestrator.ScanAsync(doc, "ital", null, null, token);
                        CheckBackup(ital.IsComplete && ital.UsedSnapshotCache && !ital.UsedResultCache &&
                            ital.Snapshot.FormattingScope == "ital", "incorrect scope reuse");
                        sub.Issues[0].IsIgnored = true;
                        var again = await ScannerOrchestrator.ScanAsync(doc, "sub", null, null, token);
                        CheckBackup(again.UsedResultCache && again.Issues.Select(Key).SequenceEqual(sub.Issues.Select(Key)) &&
                            !again.Issues[0].IsIgnored && again.Issues[0].IssueId != sub.Issues[0].IssueId,
                            "module switch dropped or mutated the earlier result");

                        var all = await ScannerOrchestrator.ScanAsync(doc, "all", null, null, token);
                        CheckBackup(all.IsComplete && doc.Saved, "read-only scan changed the saved state");
                        string hash = DocumentStateManager.ComputeSettingsHash(settings);
                        CheckBackup(all.Snapshot.FormattingScope == "all" &&
                            !DocumentStateManager.TryGetReusableSnapshot(doc, SnapshotFeatures.Italics, hash, out _),
                            "candidate-only index was returned as a complete index");
                        bool rejected = false;
                        try { await ScannerOrchestrator.ScanAsync(doc, "unknown", null, null, token); }
                        catch (ArgumentException) { rejected = true; }
                        CheckBackup(rejected, "unknown module accepted via full scan cache");
                    }
                }
                finally
                {
                    try
                    {
                        if (doc != null) DocumentStateManager.InvalidateDocument(doc);
                        other?.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                        doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}

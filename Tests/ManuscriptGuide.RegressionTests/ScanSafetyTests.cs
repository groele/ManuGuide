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
            Run("Positioned text accepts only verified nesting and rejects stale field intervals", () =>
            {
                bool Outer(int left, int right) => DocumentSnapshotBuilder.StartsOuterField(3, 30, 9, 22, left, right);
                AssertTrue(Outer(22, 24) && Outer(26, 30) && !Outer(10, 21), "bad outer field or nested edge");
                foreach (var edge in new[] { (1, 2), (3, 8), (8, 12), (9, 22), (10, 22), (15, 25), (17, 13), (25, 31) })
                {
                    try { Outer(edge.Item1, edge.Item2); }
                    catch (InvalidOperationException) { continue; }
                    throw new InvalidOperationException("invalid field silently ignored");
                }
            });
            Run("Combined text protection preserves native intersections, source kinds and cancellation", () =>
            {
                const int origin = 11;
                const string text = "A $x$ B\rReferences\r[1] entry";
                var ranges = new System.Collections.Generic.List<ProtectedTextRange> {
                    new ProtectedTextRange { Start = origin + 3, End = origin + 5, Source = "word-omath" },
                    new ProtectedTextRange { Start = origin + 20, End = origin + 22, Source = "word-field" } };
                var notices = ProtectedRangeService.CompleteTextProtection(ranges, text, origin, true, true, CancellationToken.None);
                AssertTrue(notices.Count == 0 && ranges.Count == 2 && ranges[0].Start == origin + 2 &&
                    ranges[0].End == origin + 5 && ranges[0].Source.Contains("word-omath") && ranges[0].Source.Contains("latex-inline") &&
                    ranges[1].Start == origin + 8 && ranges[1].End == origin + text.Length &&
                    ranges[1].Source.Contains("references-heading") && ranges[1].Source.Contains("word-field"),
                    "merged ranges lost coordinates or source types");
                ranges.Clear();
                ProtectedRangeService.CompleteTextProtection(ranges, text, origin, false, false, CancellationToken.None);
                AssertTrue(ranges.Count == 0, "disabled protection created a range");
                try { ProtectedRangeService.CompleteTextProtection(ranges, text, origin, true, true, new CancellationToken(true)); }
                catch (OperationCanceledException) { return; }
                throw new InvalidOperationException("cancelled text analysis returned a result");
            });
            Run("Numbered bilingual reference headings agree in scans, live checks and edit refresh", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    const string prefix = "Body\rReference list\t15\r";
                    foreach (string title in new[] { "Reference", "REFERENCES", "Bibliography", "Works cited",
                        "Literature cited", "Works\vCited", "参考文献", "参考资料", "引用文献", "Reference list",
                        "References cited", "References and notes", "参考文献（References）", "References (参考文献)",
                        "12. Reference list", "4．Literature cited", "8、引用文献", "7）参考资料", "5) References cited",
                        "1 References and notes", "2参考文献（References）", "3. References (参考文献)" })
                    {
                        string line = " \t" + title + " ： \r";
                        string text = prefix + line + "Smith 2023";
                        var section = ProtectedRangeService.FindReferencesSectionInText(text, 42, CancellationToken.None);
                        AssertTrue(section != null && section.Start == 42 + prefix.Length && section.End == 42 + text.Length &&
                            !LiveTargetProtection.IsReferenceTarget(text, prefix.Length) &&
                            LiveTargetProtection.IsReferenceTarget(text, prefix.Length + 1) &&
                            LiveTargetProtection.IsReferenceTarget(text, text.Length), "heading boundary " + title);
                        AssertTrue(WordWriteGuard.NeedsProtectionRefresh("old", title, () => line), "skipped edited " + title);
                        // Any nonempty slice could be the last edit completing this title.
                        for (int i = 0; i < title.Length; ++i)
                            for (int j = i + 1; j <= title.Length; ++j)
                                AssertTrue(ProtectedRangeService.CouldCompleteReferenceHeading(title.Substring(i, j - i)),
                                    "skipped partial edit in " + title);
                    }
                    foreach (string br in new[] { "\r\n", "\n", "\v", "\f", "\a", "\u2028", "\u2029" })
                    {
                        string text = "body" + br + "6. Reference list" + br + "more";
                        var section = ProtectedRangeService.FindReferencesSectionInText(text, 0, CancellationToken.None);
                        AssertTrue(section != null && section.Start == 4 + br.Length, "soft line boundary");
                    }
                    const string left = "\u0013 ADDIN\rReference list\r\u0015\r300K\r7. Literature cited\r";
                    AssertTrue(LiveTargetProtection.TryProject(left + "300K\r", left, "300K", "\r", 1,
                        out string view, out int end) && !LiveTargetProtection.IsReferenceTarget(view, 6) &&
                        LiveTargetProtection.IsReferenceTarget(view, end), "live field projection before bibliography");
                }
            });
            Run("Reference protection ignores prose, TOC rows and disabled settings", () =>
            {
                var settings = new PluginSettings();
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    foreach (string candidate in new[] { "References to prior work", "1. Reference listed here",
                        "6. References are given below.", "引用文献见附录", "References and notes .... 4",
                        "Reference list\t13", "4. 引用文献……15", "Literature cited\t\u0001", "1.2 Reference list",
                        "Supplementary references", "Reference list: Smith", "已引用文献" })
                    {
                        string text = "Body\r" + candidate + "\r300K";
                        AssertTrue(ProtectedRangeService.FindReferencesSectionInText(text, 0, CancellationToken.None) == null &&
                            !LiveTargetProtection.IsReferenceTarget(text, text.Length) &&
                            !WordWriteGuard.NeedsProtectionRefresh("old", "References", () => candidate + "\r"),
                            "false reference boundary " + candidate);
                    }
                }
                settings.EnabledRules["global.filter_references_and_citations"] = false;
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    const string text = "Body\r6. Reference list\r300K";
                    AssertTrue(!LiveTargetProtection.IsReferenceTarget(text, text.Length) &&
                        !WordWriteGuard.NeedsProtectionRefresh("old", "6. Reference list", () => text),
                        "disabled reference filter still active");
                }
            });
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

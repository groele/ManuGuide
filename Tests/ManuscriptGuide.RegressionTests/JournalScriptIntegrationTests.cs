using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private const string ScriptIntegrationSource =
            "set latin = [\"in situ\", \"ex situ\"]\r\n" +
            "rule \"拉丁短语\" $latin -> keep italic word nocase fix\r\n" +
            "rule \"缩略语\" [\"shg\", \"afm\"] -> upper upright fix\r\n" +
            "rule \"薄膜\" \"film\" -> \"thin film\" fix\r\n" +
            "rule \"用词\" \"utilize\" -> \"use\" note \"请核对用词。\"";

        private static PluginSettings ScriptIntegrationSettings(string source = ScriptIntegrationSource,
            params JournalRule[] manual)
        {
            var settings = CustomJournal(manual);
            var journal = settings.JournalStandards.Single();
            journal.RuleScript = source;
            journal.ScriptEnabled = true;
            journal.ScriptAllowFix = true;
            return settings;
        }

        private static void RunJournalScriptIntegrationTests()
        {
            Run("Journal script alone enables custom scans without persisting generated rules", () =>
            {
                var settings = ScriptIntegrationSettings();
                var journal = settings.JournalStandards.Single();
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    AssertEqual(10, DiagnosticModuleRegistry.FullScanModuleCount, "script-only full scan");
                    AssertEqual(1, DiagnosticModuleRegistry.FullScanModules.Count(x => x.ModuleType == "custom"),
                        "script-only custom module missing or repeated");
                    AssertTrue((DiagnosticModuleRegistry.GetRequiredSnapshotFeatures("custom") & SnapshotFeatures.Italics) != 0,
                        "script-only font probe not scheduled");
                    var first = JournalStandards.Effective(journal).Rules;
                    var ids = first.Select(x => x.Id).ToArray();
                    AssertTrue(ids.SequenceEqual(new[] { "script:2:1", "script:2:2", "script:3:1", "script:3:2",
                        "script:4:1", "script:5:1" }) &&
                        JournalStandards.Effective(journal).Rules.Select(x => x.Id).SequenceEqual(ids) &&
                        journal.Rules.Count == 0, "expanded rules escaped into the source or changed identity");

                    var rows = CustomScan("In situ ex situ shg SHG AFm SHG2 xshg film thin film Film utilize");
                    AssertEqual(6, rows.Count, "case, boundaries, preferred phrase or style count");
                    AssertTrue(rows.All(i => i.Type == "custom") && rows.Count(i => i.CanAutoFix) == 5 &&
                        rows.Single(i => i.Subtype == "script:2:1").RecommendFix == "In situ" &&
                        rows.Single(i => i.Subtype == "script:2:2").JournalItalic == true &&
                        rows.Single(i => i.OriginalText == "shg").RecommendFix == "SHG" &&
                        rows.Single(i => i.OriginalText == "AFm").JournalItalic == false &&
                        rows.Single(i => i.OriginalText == "film").RecommendFix == "thin film", "wrong script action");
                    var tip = rows.Single(i => i.OriginalText == "utilize");
                    AssertTrue(!tip.CanAutoFix && tip.RecommendFix == "use" && tip.Desc.Contains("请核对用词"),
                        "missing line-level fix token became writable or lost its suggestion");
                    AssertEqual(5, ReviewPlan.Create(rows, "", ReviewFilter.All).Changes.Count, "manual suggestion in batch");

                    journal.ScriptEnabled = journal.ScriptAllowFix = false;
                    AssertTrue(DiagnosticModuleRegistry.FullScanModuleCount == 9 &&
                        !DiagnosticModuleRegistry.FullScanModules.Any(x => x.ModuleType == "custom") &&
                        DiagnosticModuleRegistry.GetRequiredSnapshotFeatures("custom") == SnapshotFeatures.StandardText &&
                        CustomScan("In situ shg film utilize").Count == 0, "disabled script still active");
                }
            });

            Run("Journal script snapshots, cache identity and old edit permissions follow the current policy", () =>
            {
                var settings = ScriptIntegrationSettings();
                var journal = settings.JournalStandards.Single();
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    string Hash() => DocumentStateManager.ComputeSettingsHash(settings);
                    var row = CustomScan("film").Single();
                    var saved = SettingsManager.CreateReadSnapshot();
                    string originalHash = Hash();
                    AssertEqual(originalHash, DocumentStateManager.ComputeSettingsHash(saved), "snapshot hash drift");
                    // Script IDs are intentionally predictable across different journals.
                    using (SettingsManager.UseReadSnapshot(ScriptIntegrationSettings()))
                        AssertTrue(!IssueMetadataService.Enrich(row).CanAutoFix,
                            "a different journal inherited a same-line script edit");
                    row = CustomScan("film").Single();
                    journal.ScriptAllowFix = false;
                    string readOnlyHash = Hash();
                    var advice = CustomScan("film").Single();
                    AssertTrue(readOnlyHash != originalHash && !advice.CanAutoFix && advice.RecommendFix == "thin film" &&
                        !IssueMetadataService.Enrich(row).CanAutoFix, "global revocation ignored by scan, cache or write");
                    journal.ScriptEnabled = false;
                    AssertTrue(Hash() != readOnlyHash && CustomScan("film").Count == 0,
                        "disabled script reused same-source preview results");
                    journal.ScriptEnabled = true;
                    journal.ScriptAllowFix = true;
                    AssertTrue(!IssueMetadataService.Enrich(advice).CanAutoFix && Hash() == originalHash,
                        "a previous preview silently gained write permission");
                    row = CustomScan("film").Single();
                    journal.RuleScript = ScriptIntegrationSource.Replace("thin film", "blue film");
                    var changed = CustomScan("film").Single();
                    AssertTrue(Hash() != originalHash && changed.Subtype == row.Subtype && changed.CanAutoFix &&
                        changed.RecommendFix == "blue film" && !IssueMetadataService.Enrich(row).CanAutoFix,
                        "same line and index reused an obsolete replacement");
                    journal.ScriptEnabled = journal.ScriptAllowFix = false;
                    AssertTrue(!IssueMetadataService.Enrich(changed).CanAutoFix && Hash() != readOnlyHash,
                        "disabled script retained an actionable finding");
                    using (SettingsManager.UseReadSnapshot(saved))
                    {
                        var frozen = saved.JournalStandards.Single();
                        AssertTrue(frozen.RuleScript == ScriptIntegrationSource && frozen.ScriptEnabled &&
                            frozen.ScriptAllowFix && frozen.Rules.Count == 0 &&
                            CustomScan("film").Single().RecommendFix == "thin film", "snapshot retained mutable script state");
                    }
                }
            });

            Run("Journal script probes and findings respect protected gaps, preferred casing and partial fonts", () =>
            {
                var settings = ScriptIntegrationSettings();
                const string text = "in situ SHG shg in situ";
                var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = 11 },
                    new SnapshotTextSpan { Start = 16, End = text.Length });
                var italics = new FormattingIndex();
                italics.AddRange(0, 2);
                italics.AddRange(8, 11);
                italics.AddRange(16, text.Length);
                italics.SortAndMerge();
                snapshot.Italics = italics;
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var probes = JournalScanner.ItalicCandidates(text, snapshot.ScannableRanges, settings, CancellationToken.None)
                        .Select(x => text.Substring(x.Start, x.End - x.Start)).ToArray();
                    AssertTrue(probes.SequenceEqual(new[] { "in situ", "SHG", "in situ" }),
                        "probe leaked into a protected gap or omitted the correct spelling");
                    using (DocumentScanContext.Begin(null, snapshot))
                    {
                        var rows = IssueMetadataService.EnrichAll(new JournalScanner().Scan(null));
                        AssertTrue(rows.Count == 2 && rows.All(x => x.CanAutoFix && x.OriginalText == x.RecommendFix) &&
                            rows.Single(x => x.Start == 0).JournalItalic == true &&
                            rows.Single(x => x.Start == 8).JournalItalic == false, "mixed style or protected span leaked");
                    }
                    var priority = JournalPrecedence.Create(snapshot, settings, CancellationToken.None);
                    AssertTrue(priority != null && priority.Conflicts("ital", "LatinUpright", "ital.latin_phrase_upright",
                        16, text.Length, "in situ"), "built-in scanner could reverse the script on rescan");
                    snapshot.Features = SnapshotFeatures.StandardText;
                    using (DocumentScanContext.Begin(null, snapshot))
                        AssertEqual(0, new JournalScanner().Scan(null).Count, "missing style evidence was treated as upright");
                }
            });

            Run("One preferred style per script line and complete phrase boundaries", () =>
            {
                var settings = ScriptIntegrationSettings(
                    "rule \"缩写\" [\"aa\", \"bb\"] -> \"X\" italic fix\n" +
                    "rule \"薄膜\" \"film\" -> \"thin film\" word fix");
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var rows = CustomScan("X within film thin film X");
                    AssertEqual(3, rows.Count, "duplicate preferred form or missed word");
                    AssertTrue(rows.Count(r => r.OriginalText == "X" && r.JournalItalic == true) == 2 &&
                        rows.Single(r => r.OriginalText == "film").Start == 9, "preferred phrase starts inside a word");
                    AssertEqual(3, ReviewPlan.Create(rows, "", ReviewFilter.All).Changes.Count, "same-range duplicates");
                }
            });

            Run("Manual and generated rules share cycle, alternative and opposite-style safeguards", () =>
            {
                var reverse = CustomRule("blue", "red");
                var competing = CustomRule("film", "thick film");
                var opposite = CustomRule("in situ", "");
                reverse.WholeWord = competing.WholeWord = opposite.WholeWord = true;
                opposite.Italic = false;
                var settings = ScriptIntegrationSettings(ScriptIntegrationSource + "\n" +
                    "rule \"颜色\" [\"red\", \"green\"] -> [\"green\", \"blue\"] fix", reverse, competing, opposite);
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var rows = CustomScan("red green blue film in situ");
                    AssertTrue(rows.Count == 6 && rows.All(i => i.JournalConflict && !i.CanAutoFix) &&
                        ReviewPlan.Create(rows, "", ReviewFilter.All).Changes.Count == 0, "cross-source conflict escaped");
                    reverse.Enabled = competing.Enabled = opposite.Enabled = false;
                    var allowed = CustomScan("red film in situ");
                    AssertTrue(allowed.Count == 3 && allowed.All(x => x.CanAutoFix && !x.JournalConflict),
                        "effective rule cache ignored a manual edit");
                    reverse.Enabled = true;
                    var stale = allowed.Single(x => x.OriginalText == "red");
                    AssertTrue(!IssueMetadataService.Enrich(stale).CanAutoFix && stale.JournalConflict,
                        "re-enabled manual inverse failed to revoke existing script edit");
                    var journal = settings.JournalStandards.Single();
                    journal.ScriptEnabled = journal.ScriptAllowFix = false;
                    var manual = CustomScan("red blue").Single();
                    AssertTrue(manual.Subtype == reverse.Id && manual.CanAutoFix && journal.Rules.Count == 3,
                        "script switch erased or disabled an independent manual rule");
                }
            });
        }

        private static void RunJournalScriptWordTests()
        {
            RunBackupTest("Word script-only journal cache, revoked edits, fields, mixed actions, undo and rescan", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    var settings = ScriptIntegrationSettings();
                    var journal = settings.JournalStandards.Single();
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        const string input = "In situ shg film and thin film; utilize.\r$shg$\r\rReferences\rshg";
                        doc.Content.Text = input;
                        doc.Range(0, 7).Font.Italic = 0;
                        doc.Range(8, 11).Font.Italic = -1;
                        int insert = input.IndexOf("\r\r", StringComparison.Ordinal) + 1;
                        var field = doc.Fields.Add(doc.Range(insert, insert), Word.WdFieldType.wdFieldQuote, "\"shg\"", false);
                        field.Update();
                        doc.SaveAs2(Path.Combine(root, "script-journal.docx"), Word.WdSaveFormat.wdFormatXMLDocument,
                            AddToRecentFiles: false);
                        string original = doc.Content.Text;
                        string code = field.Code.Text;
                        CheckBackup(field.Result.Text == "shg", "field fixture failed");
                        bool OriginalIntact() => doc.Content.Text == original && doc.Range(0, 7).Font.Italic == 0 &&
                            doc.Range(8, 11).Font.Italic == -1 && field.Code.Text == code && field.Result.Text == "shg";

                        var first = await ScannerOrchestrator.ScanAsync(doc, "custom", null, null, CancellationToken.None);
                        var cached = await ScannerOrchestrator.ScanAsync(doc, "custom", null, null, CancellationToken.None);
                        CheckBackup(first.IsComplete && first.Issues.Count == 4 && !first.WasTruncated &&
                            cached.UsedResultCache && cached.Issues.Count == 4 &&
                            cached.Issues.All(i => i.Start < input.IndexOf('\r') && i.Type == "custom") &&
                            cached.Issues.Count(i => i.CanAutoFix) == 3, "script-only cache or protection failed");
                        journal.ScriptAllowFix = false;
                        var readOnly = await ScannerOrchestrator.ScanAsync(doc, "custom", null, null, CancellationToken.None);
                        CheckBackup(readOnly.IsComplete && !readOnly.UsedResultCache && readOnly.Issues.Count == 4 &&
                            readOnly.Issues.All(i => !i.CanAutoFix) && OriginalIntact(), "cache reused withdrawn permission");
                        journal.ScriptAllowFix = true;

                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add);
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        IssueItem[] Rows() => list.Items.Cast<IssueItem>().ToArray();
                        string State() => string.Join(" | ", Rows().Select(i => $"{i.Type}/{i.OriginalText}/{i.CanAutoFix}"))
                            + " " + string.Join(" | ", notices);
                        void Click(string method, IssueItem issue) => typeof(TaskPaneWPFControl)
                            .GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = issue.IssueId }, null });

                        ((Button)pane.FindName("btnJournal")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(await pane.RunJournalScanAsync() && Rows().Length == 4 &&
                            Rows().Count(i => i.CanAutoFix) == 3, "script-only journal pane " + State());
                        var stale = Rows().Single(i => i.OriginalText == "shg");
                        journal.ScriptEnabled = journal.ScriptAllowFix = false;
                        Click("AcceptIssue_Click", stale);
                        CheckBackup(!stale.IsFixed && !stale.CanAutoFix && OriginalIntact(),
                            "disabled script could still write a visible row " + State());
                        journal.ScriptEnabled = journal.ScriptAllowFix = true;
                        notices.Clear();

                        CheckBackup(await pane.RunScanAsync("custom") && Rows().Length == 4, "rescan after enable " + State());
                        foreach (var issue in Rows().Where(i => i.OriginalText == "In situ" || i.OriginalText == "shg"))
                        {
                            Click("AcceptIssue_Click", issue);
                            CheckBackup(issue.IsFixed && (issue.OriginalText == "In situ"
                                ? doc.Content.Text == original && doc.Range(0, 7).Font.Italic == -1
                                : doc.Range(8, 11).Text == "SHG" && doc.Range(8, 11).Font.Italic == 0),
                                "single script action " + State());
                            Click("UndoIssue_Click", issue);
                            CheckBackup(!issue.IsFixed && OriginalIntact(), "script undo changed text or font " + State());
                        }
                        CheckBackup(await pane.RunScanAsync("all") && Rows().Count(i => i.Type == "custom") == 4,
                            "full scan missed generated rules " + State());
                        CheckBackup(await pane.RunScanAsync("custom") && Rows().Length == 4, "before batch " + State());
                        await pane.RunReviewCommandAsync(ReviewCommand.FixVisible);
                        string corrected = original.Replace("shg film and", "SHG thin film and");
                        CheckBackup(doc.Content.Text == corrected && doc.Range(0, 7).Font.Italic == -1 &&
                            doc.Range(8, 11).Font.Italic == 0 && field.Code.Text == code && field.Result.Text == "shg" &&
                            doc.Fields.Count == 1, "batch touched protected text, advice or a preferred phrase " + State());
                        CheckBackup(await pane.RunScanAsync("custom") && Rows().Length == 1 &&
                            Rows()[0].OriginalText == "utilize" && Rows()[0].RecommendFix == "use" && !Rows()[0].CanAutoFix,
                            "second scan would change corrected text " + State());
                        foreach (string module in new[] { "all", "ital" })
                            CheckBackup(await pane.RunScanAsync(module) && !Rows().Any(i =>
                                i.Type == "ital" && i.Subtype == "LatinUpright" && i.Start == 0),
                                "built-in rule would reverse script italic " + State());
                        CheckBackup(notices.Count == 0 && doc.Content.Text == corrected,
                            "unexpected script notice or document change " + State());
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}

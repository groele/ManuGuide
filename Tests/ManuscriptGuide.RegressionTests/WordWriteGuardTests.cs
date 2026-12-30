using System;
using System.Linq;
using System.Windows.Controls;
using System.Runtime.InteropServices;
using Manuscript_guide.Models;
using Manuscript_guide.UI;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private sealed class UnavailableWordObject : RealProxy
        {
            internal UnavailableWordObject(Type type) : base(type) { }
            public override IMessage Invoke(IMessage msg) =>
                new ReturnMessage(new COMException("Word unavailable"), (IMethodCallMessage)msg);
        }

        private static void RunWordWriteGuardTests()
        {
            Run("Live projection rejects partial fields, nested codes and shifted evidence", () =>
            {
                string field = "\u0013 ADDIN References\r$x$ \u0015";
                string left = "A\r" + field + "\r\a";
                string right = "\r参考文献：\rmore";
                AssertTrue(LiveTargetProtection.TryProject(left + "300K" + right, left, "300K", right, 1,
                    out string text, out int end) && text == "A\r\u0001\r300K" + right && end == 8, "table after field");
                AssertTrue(!LiveTargetProtection.TryProject(field, "\u0013 ", "ADDIN", field.Substring(7), 1, out _, out _),
                    "target inside code");
                foreach (var bad in new[] { field + field, field.TrimEnd('\u0015'), "\u0013" + field + "\u0015",
                    field + "\u0014", "text", "\u0013\u0015" })
                    AssertTrue(!LiveTargetProtection.TryProject(bad + "x", bad, "x", "", 1, out _, out _), "invalid field accepted");
                AssertTrue(!LiveTargetProtection.TryProject(left + "300K", left, "400K", "", 1, out _, out _), "changed target");
                foreach (var formula in new[] { "$x$", "$$x$$", @"\(x\)", @"\[x\]", @"\begin{align}x\end{align}" })
                    AssertTrue(ProtectedRangeService.MayContainLatex(formula), "missed delimiter");
            });

            Run("Protection refresh detects split headings and formula delimiters without reading ordinary numeric edits", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    string Unexpected() => throw new InvalidOperationException("unnecessary paragraph read");
                    AssertTrue(!WordWriteGuard.NeedsProtectionRefresh("300K", "300 K", Unexpected) &&
                        !WordWriteGuard.NeedsProtectionRefresh("in situ", "in situ", Unexpected), "common fast path");
                    AssertTrue(WordWriteGuard.NeedsProtectionRefresh("List", "erences", () => "References\r") &&
                        WordWriteGuard.NeedsProtectionRefresh("资料", "文献", () => "  参考文献：\r") &&
                        WordWriteGuard.NeedsProtectionRefresh("!", "$", Unexpected) &&
                        WordWriteGuard.NeedsProtectionRefresh("?", "]", () => "x \\]") &&
                        WordWriteGuard.NeedsProtectionRefresh("alig", "align", () => "x \\end{align}"),
                        "new references or formula boundary was missed");
                    AssertTrue(!WordWriteGuard.NeedsProtectionRefresh("List", "erences", () => "References to data\r"),
                        "a sentence containing a heading word invalidated the review");
                }
            });
            Run("Word write protection rejects missing and failing COM evidence", () =>
            {
                var doc = (Word.Document)new UnavailableWordObject(typeof(Word.Document)).GetTransparentProxy();
                var range = (Word.Range)new UnavailableWordObject(typeof(Word.Range)).GetTransparentProxy();
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    AssertTrue(ProtectedRangeService.IsRangeProtected(null) && ProtectedRangeService.IsRangeProtected(range) &&
                        ProtectedRangeService.IsRangeProtected(doc, 0, 1), "unavailable COM evidence authorized a write");
                    AssertTrue(!WordWriteGuard.TryValidateDocument(doc, out var message) && !string.IsNullOrEmpty(message) &&
                        !WordWriteGuard.TryValidateTarget(doc, range, 0, "x", out _), "unavailable document authorized a write");
                }
            });
        }

        private static void RunWordWriteGuardWordTests()
        {
            RunBackupTest("Word stops a review at a new heading and preserves a moved marker on ignore", async root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    var journal = new JournalStandard { Name = "Structure" };
                    journal.Rules.Add(new JournalRule { Category = "Heading", Source = "List", Replacement = "erences", AllowFix = true });
                    var settings = new PluginSettings { ActiveJournalId = journal.Id, EnabledRules = { ["global.auto_backup_before_bulk_fix"] = false } };
                    settings.JournalStandards.Add(journal);
                    settings.EnabledRules["global.auto_backup_before_bulk_fix"] = false;
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        doc = app.Documents.Add();
                        doc.Content.Text = "RefList\r300K";
                        pane = new TaskPaneWPFControl(app, message => { });
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        CheckBackup(await pane.RunScanAsync("all"), "initial scan");
                        var rows = list.Items.Cast<IssueItem>().ToList();
                        var heading = rows.First(i => i.Type == "custom");
                        var number = rows.First(i => i.OriginalText == "300K");
                        list.SelectedItem = heading;
                        pane.ProcessSelectedIssue(false);
                        list.SelectedItem = number;
                        pane.ProcessSelectedIssue(false);
                        CheckBackup(heading.IsFixed && !number.IsFixed && doc.Content.Text == "References\r300K\r", "old protection reused");

                        doc.Content.Text = "300K 300K";
                        CheckBackup(await pane.RunScanAsync("data"), "duplicate scan");
                        var first = list.Items.Cast<IssueItem>().First(i => i.Start == 0);
                        var moved = doc.Range(5, 9);
                        var bookmark = CorrectionTracker.CreateBookmarkName(first.IssueId, first.Type);
                        doc.Bookmarks.Add(bookmark, moved);
                        ShadingManager.ApplyActiveShading(moved, "cleanup", true);
                        var shade = moved.Shading.BackgroundPatternColor;
                        list.SelectedItem = first;
                        pane.ProcessSelectedIssue(true);
                        CheckBackup(first.IsIgnored && doc.Bookmarks.Exists(bookmark) &&
                            moved.Shading.BackgroundPatternColor == shade, "ignore removed a moved marker");

                        doc.Content.Text = "$300K CLOSE";
                        journal.Rules.Add(new JournalRule { Category = "Delimiter", Source = "CLOSE", Replacement = "$", AllowFix = true });
                        CheckBackup(await pane.RunScanAsync("all"), "delimiter scan");
                        CheckBackup(list.Items.Cast<IssueItem>().Any(i => i.OriginalText == "300K"), "missing numeric diagnostic");
                        await pane.FixCurrentIssuesAsync(true);
                        CheckBackup(doc.Content.Text == "$300K $\r", "batch continued after a new formula delimiter");
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    if (doc != null) CorrectionTracker.Instance.Clear(doc);
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
            Run("Word correction guards reject moved, cross-story and protected bookmarks and retain undo coordinates", () =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                var tracker = CorrectionTracker.Instance;
                try
                {
                    doc = app.Documents.Add();
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        const string original = "300K 300K 300 K";
                        doc.Content.Text = original;
                        var empty = Array.Empty<ProtectedTextRange>();
                        var blocked = new[] { new ProtectedTextRange { Start = 0, End = 4, Source = "test" } };
                        using (WordWriteGuard.UseProtection(doc, blocked))
                        {
                            AssertTrue(!WordWriteGuard.TryValidateTarget(doc, doc.Range(0, 4), 0, "300K", out _), "outer scope");
                            using (WordWriteGuard.UseProtection(doc, empty))
                                AssertTrue(WordWriteGuard.TryValidateTarget(doc, doc.Range(0, 4), 0, "300K", out string reason),
                                    "inner scope " + reason);
                            AssertTrue(!WordWriteGuard.TryValidateTarget(doc, doc.Range(0, 4), 0, "300K", out _), "outer scope not restored");
                        }
                        string id = Guid.NewGuid().ToString("N");
                        string name = tracker.CreateBookmark(doc, id, doc.Range(0, 4), "data");
                        AssertTrue(name != null, "creating pending bookmark");
                        doc.Bookmarks.Add(name, doc.Range(5, 9));
                        AssertTrue(!tracker.ExecuteTextCorrection(doc, id, "data", "300 K") &&
                            doc.Content.Text == original + "\r", "moved bookmark changed the duplicate");
                        var header = doc.Sections[1].Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                        header.Range.Text = "300K";
                        var foreign = header.Range.Duplicate;
                        foreign.End = foreign.Start + 4;
                        doc.Bookmarks.Add(name, foreign);
                        AssertTrue(!tracker.ExecuteTextCorrection(doc, id, "data", "300 K") &&
                            doc.Content.Text == original + "\r", "header bookmark authorized a body edit");
                        doc.Bookmarks.Add(name, doc.Range(0, 4));
                        AssertTrue(tracker.ExecuteTextCorrection(doc, id, "data", "300 K"), "retry on original position");
                        string applied = doc.Content.Text;
                        int duplicate = applied.LastIndexOf("300 K", StringComparison.Ordinal);
                        doc.Bookmarks.Add(name, doc.Range(duplicate, duplicate + 5));
                        AssertTrue(!tracker.ExecuteUndo(doc, id, "data", true) && tracker.CanUndo(doc, id) &&
                            doc.Content.Text == applied, "moved undo touched a repeated token");
                        doc.Bookmarks.Add(name, doc.Range(0, 5));
                        AssertTrue(tracker.ExecuteUndo(doc, id, "data", true) && doc.Content.Text == original + "\r",
                            "valid retry changed a neighbor");
                        tracker.Clear(doc);

                        doc.Content.Text = "300K 300K 300K";
                        var ids = new string[3];
                        for (int n = 2; n >= 0; n--)
                        {
                            ids[n] = Guid.NewGuid().ToString("N");
                            AssertTrue(tracker.CreateBookmark(doc, ids[n], doc.Range(n * 5, n * 5 + 4), "data") != null &&
                                tracker.ExecuteTextCorrection(doc, ids[n], "data", "300 K"), "descending edit " + n);
                        }
                        foreach (int n in new[] { 1, 0, 2 })
                            AssertTrue(tracker.ExecuteUndo(doc, ids[n], "data", true), "reversed undo range " + n);
                        AssertEqual("300K 300K 300K\r", doc.Content.Text, "rebased undo");
                        tracker.Clear(doc);

                        doc.Content.Text = "Test 300K\rReferences\r300K";
                        var citation = doc.Fields.Add(doc.Range(0, 0), Word.WdFieldType.wdFieldQuote, "\"References\"", false);
                        citation.Update();
                        int beforeHeading = doc.Content.End - "300K\rReferences\r300K\r".Length;
                        int lastNumber = doc.Content.End - 5;
                        AssertTrue(LiveTargetProtection.TryCheck(doc, beforeHeading, "300K", out bool denied) && !denied &&
                            WordWriteGuard.TryValidateTarget(doc, doc.Range(beforeHeading, beforeHeading + 4), beforeHeading, "300K", out _),
                            "outside a live field");
                        AssertTrue(LiveTargetProtection.TryCheck(doc, lastNumber, "300K", out denied) && denied &&
                            !WordWriteGuard.TryValidateTarget(doc, doc.Range(lastNumber, lastNumber + 4), lastNumber, "300K", out _),
                            "reference after a field");
                        doc.Range(lastNumber - 11, lastNumber - 1).Text = "Discussion";
                        AssertTrue(WordWriteGuard.TryValidateTarget(doc, doc.Range(lastNumber, lastNumber + 4), lastNumber, "300K", out _),
                            "stale heading after a same-length edit");
                        doc.Content.Text = "$300K$\rReferences\r300K";
                        id = Guid.NewGuid().ToString("N");
                        AssertTrue(tracker.CreateBookmark(doc, id, doc.Range(1, 5), "data", true) != null, "fixture anchor");
                        bool changed = (bool)typeof(CorrectionTracker).GetMethod("ExecuteCorrection").Invoke(tracker,
                            new object[] { doc, id, "data", "300 K", null, true });
                        AssertTrue(!changed && doc.Content.Text == "$300K$\rReferences\r300K\r", "legacy bool bypassed protection");

                        var field = doc.Fields.Add(doc.Range(0, 0), Word.WdFieldType.wdFieldQuote, "\"300K\"", false);
                        field.Update();
                        var result = field.Result;
                        using (WordWriteGuard.UseProtection(doc, empty))
                            AssertTrue(!WordWriteGuard.TryValidateTarget(doc, result, result.Start, result.Text, out _),
                                "a field result became writable");
                        int tail = doc.Content.End - 5;
                        AssertTrue(ProtectedRangeService.IsRangeProtected(doc, tail, tail + 4), "reference after hidden field code");
                        doc.Content.Text = "abcd 300K";
                        var equation = doc.OMaths.Add(doc.Range(0, 4));
                        var middle = doc.Range(equation.Start + 1, equation.Start + 2);
                        AssertTrue(!WordWriteGuard.TryValidateTarget(doc, middle, middle.Start, middle.Text, out _), "partial native formula");

                        doc.Protect(Word.WdProtectionType.wdAllowOnlyReading, NoReset: true);
                        AssertTrue(!WordWriteGuard.TryValidateDocument(doc, out _), "restricted document authorized");
                    }
                }
                finally
                {
                    if (doc != null) tracker.Clear(doc);
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}

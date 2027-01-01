using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static PluginSettings CleanupOptions(bool units, bool labels)
        {
            var options = new PluginSettings();
            options.EnabledRules["cleanup.unit_nbsp"] = units;
            options.EnabledRules["cleanup.label_nbsp"] = labels;
            return options;
        }

        private static string ApplyCleanupToText(string source, params string[] expectedRules)
        {
            var issues = IssueMetadataService.EnrichAll(ScanText("cleanup", source));
            AssertTrue(issues.Select(i => i.Subtype).SequenceEqual(expectedRules),
                "cleanup candidates: " + string.Join(", ", issues.Select(i => i.Subtype)));
            string result = source;
            var plan = MutationPlan.BuildDescending(issues);
            AssertEqual(issues.Count, plan.Count, "overlapping cleanup recommendations");
            foreach (var issue in plan)
            {
                AssertTrue(issue.CanAutoFix && issue.RuleId == "cleanup." + issue.Subtype, "unregistered cleanup rule");
                AssertEqual(issue.OriginalText, result.Substring(issue.Start, issue.End - issue.Start), "unanchored edit");
                AssertEqual(issue.OriginalText.Replace(" ", ""),
                    issue.RecommendFix.Replace(" ", "").Replace("\u00a0", ""), "non-space edit");
                AssertTrue(issue.RecommendFix.Trim().Length != 0, "empty Word anchor");
                result = result.Remove(issue.Start, issue.End - issue.Start).Insert(issue.Start, issue.RecommendFix);
            }
            AssertEqual(0, ScanText("cleanup", result).Count, "repeat scan not idempotent");
            return result;
        }

        private static void RunManuscriptCleanupTests()
        {
            Run("Only known module prefixes and exact bookmark IDs are owned", () =>
            {
                string id = Guid.NewGuid().ToString("N");
                var prefixes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (string module in DiagnosticModuleRegistry.AllModules.Select(m => m.ModuleType)
                    .Concat(new[] { "keyword", "protected" }))
                {
                    string name = CorrectionTracker.CreateBookmarkName(id, module);
                    AssertTrue(name.Length <= 40 && ShadingManager.IsPluginBookmark(name) &&
                        ShadingManager.IsPluginBookmark(name.ToUpperInvariant()), "unrecognized marker for " + module);
                    AssertTrue(prefixes.Add(CorrectionTracker.GetBookmarkPrefixForModule(module)), "duplicate prefix for " + module);
                }
                AssertTrue(ShadingManager.IsPluginBookmark("mg_" + id), "legacy GUID marker lost");
                foreach (string name in new[] { null, "", "mg_cle_keep", "mg_usr_" + id, "mg_con_" + new string('z', 32),
                    "mg_con_" + id + "_copy", "mg_consistency_" + id, "other_cle_" + id })
                    AssertTrue(!ShadingManager.IsPluginBookmark(name), "claimed non-plugin bookmark " + name);
            });
            Run("Cleanup defaults, punctuation and positional stability", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    const string source = "English  prose , next. 中文   内容 ，继续。\rFig. 2 at 300 K.";
                    AssertEqual("English prose, next. 中文 内容，继续。\rFig. 2 at 300 K.",
                        ApplyCleanupToText(source, "repeated_spaces", "before_punctuation",
                            "repeated_spaces", "before_punctuation"), "default cleanup");
                    const string excluded = "  Leading and trailing   \rLeft    right\rHead\tA  B\r1  000\r" +
                        "1 : 2\r1 .25\rAlpha ...\rhttps://host/a  link\rname@example.org , and www.site.org  link\r" +
                        "A\u00a0 B\rA\u202f B\r`a  b`\rp | a  b\rC:\\dir  name\rFig. 2 A\r";
                    AssertEqual(excluded, ApplyCleanupToText(excluded), "layout, identifiers, narrow spaces or ratios changed");
                    string chinese = new string('文', 80);
                    AssertEqual(chinese + "，" + chinese,
                        ApplyCleanupToText(chinese + " ，" + chinese, "before_punctuation"), "long Chinese prose");
                }
            });
            Run("Cleanup opt-in nonbreaking spaces and independent switches", () =>
            {
                using (SettingsManager.UseReadSnapshot(CleanupOptions(true, true)))
                {
                    const string source = "Fig. 2, Table S1 and 图 3a: 300 K, 12.5 μm, 5 °C and 0.2  mV.";
                    AssertEqual("Fig.\u00a02, Table\u00a0S1 and 图\u00a03a: 300\u00a0K, 12.5\u00a0μm, 5\u00a0°C and 0.2\u00a0mV.",
                        ApplyCleanupToText(source, "label_nbsp", "label_nbsp", "label_nbsp", "unit_nbsp",
                            "unit_nbsp", "unit_nbsp", "unit_nbsp"), "opt-in spacing");
                    const string excluded = "Fig.\u00a02\r300\u00a0K and 22\u202fnm\rconfig. 2\rA12 K\r3 Kelvin\r12 volts\r10 mgmt";
                    AssertEqual(excluded, ApplyCleanupToText(excluded), "invalid unit or label");
                    AssertEqual("Fig.\u00a02 A", ApplyCleanupToText("Fig. 2 A", "label_nbsp"), "figure mistaken for unit on rescan");
                    AssertEqual("word 5\u00a0K and Fig.\u00a02 references.",
                        ApplyCleanupToText("word  5 K  and  Fig. 2  references.", "repeated_spaces", "unit_nbsp",
                            "repeated_spaces", "repeated_spaces", "label_nbsp", "repeated_spaces"), "adjacent anchors");
                }
                var options = CleanupOptions(true, false);
                options.EnabledRules["cleanup.repeated_spaces"] = false;
                options.EnabledRules["cleanup.before_punctuation"] = false;
                using (SettingsManager.UseReadSnapshot(options))
                    AssertEqual("A  sample , Fig. 1 at 3\u00a0K", ApplyCleanupToText("A  sample , Fig. 1 at 3 K", "unit_nbsp"), "unit switch");
                using (SettingsManager.UseReadSnapshot(CleanupOptions(false, true)))
                    AssertEqual("Fig.\u00a01 at 3 K", ApplyCleanupToText("Fig. 1 at 3 K", "label_nbsp"), "label switch");
            });
            Run("Cleanup protected boundaries, cancellation and result budget", () =>
            {
                using (SettingsManager.UseReadSnapshot(CleanupOptions(true, true)))
                {
                    const string sample = "Open  text\rFig. 4 at 300 K\rAlpha , beta";
                    int start = sample.IndexOf("Fig.", StringComparison.Ordinal);
                    int end = sample.IndexOf("Alpha", StringComparison.Ordinal);
                    var protectedText = CreateSnapshot(sample, new SnapshotTextSpan { End = start },
                        new SnapshotTextSpan { Start = end, End = sample.Length });
                    protectedText.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange>
                        { new ProtectedTextRange { Start = start, End = end } });
                    var scanner = new ManuscriptCleanupScanner();
                    using (DocumentScanContext.Begin(null, protectedText))
                    {
                        var rows = scanner.Scan(null);
                        AssertTrue(rows.Count == 2 && rows.All(r => r.End <= start || r.Start >= end), "protected range leaked");
                    }
                    using (var cancel = new CancellationTokenSource())
                    using (DocumentScanContext.Begin(null, protectedText, cancel.Token))
                    {
                        cancel.Cancel();
                        try { scanner.Scan(null); throw new InvalidOperationException("scan ignored cancellation"); }
                        catch (OperationCanceledException) { }
                    }
                    string dense = string.Concat(Enumerable.Repeat("Word  space\r", 510));
                    using (var ctx = DocumentScanContext.Begin(null, CreateSnapshot(dense, new SnapshotTextSpan { End = dense.Length })))
                    {
                        AssertEqual(500, scanner.Scan(null).Count, "rule limit");
                        AssertEqual(10, ctx.SuppressedIssueCount, "suppressed candidate count");
                    }
                }
            });
        }

        private static void RunWordCleanupTests()
        {
            Run("Word cleanup and NBSP edits preserve surrounding runs and undo", () =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                var tracker = CorrectionTracker.Instance;
                try
                {
                    using (SettingsManager.UseReadSnapshot(CleanupOptions(true, true)))
                    {
                        doc = app.Documents.Add();
                        doc.Content.Text = "Fine  prose , plus 300 K in Fig. 2.";
                        string original = doc.Content.Text;
                        int p = original.IndexOf("prose", StringComparison.Ordinal), k = original.IndexOf('K');
                        doc.Range(p, p + 1).Font.Italic = 1;
                        doc.Range(k, k + 1).Font.Bold = 1;
                        var rows = ScanText("cleanup", original);
                        AssertEqual(4, rows.Count, "missing Word cleanup fixtures");
                        foreach (var issue in rows)
                        {
                            string name = tracker.CreateBookmark(doc, issue.IssueId, doc.Range(issue.Start, issue.End), issue.Type);
                            AssertTrue(name != null, "missing bookmark " + issue.Subtype);
                            AssertTrue(tracker.ExecuteTextCorrection(doc, issue.IssueId, issue.Type, issue.RecommendFix), "Word fix " + issue.Subtype);
                            string expected = original.Remove(issue.Start, issue.End - issue.Start).Insert(issue.Start, issue.RecommendFix);
                            AssertEqual(expected, doc.Content.Text, "Word changed unrelated text");
                            int editedP = expected.IndexOf("prose", StringComparison.Ordinal), editedK = expected.IndexOf('K');
                            AssertTrue(doc.Range(editedP, editedP + 1).Font.Italic != 0 && doc.Range(editedK, editedK + 1).Font.Bold != 0,
                                "adjacent formatting changed");
                            AssertTrue(tracker.ExecuteUndo(doc, issue.IssueId, issue.Type), "Word undo " + issue.Subtype);
                            AssertEqual(original, doc.Content.Text, "Word undo did not restore exact spaces");
                            AssertTrue(doc.Range(p, p + 1).Font.Italic != 0 && doc.Range(k, k + 1).Font.Bold != 0, "undo lost neighboring runs");
                            doc.Bookmarks[name].Delete();
                        }
                        // The XML view may omit the last space. Verify that
                        // its native color is checked even when the prefix is uniform.
                        doc.Content.Text = "Fine prose";
                        doc.Range(0, 5).Shading.BackgroundPatternColor = Word.WdColor.wdColorYellow;
                        AssertTrue(ShadingManager.TryReadUniformFill(doc.Range(0, 5), out var uniform) &&
                            uniform == Word.WdColor.wdColorYellow, "uniform trailing space");
                        doc.Range(4, 5).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                        AssertTrue(!ShadingManager.TryReadUniformFill(doc.Range(0, 5), out _), "mixed trailing space accepted");
                        CheckWordCleanupOwnership(doc);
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

        private static void CheckWordCleanupOwnership(Word.Document doc)
        {
            const string original = "Body TODO user note more";
            doc.Content.Text = original;
            doc.Content.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
            var cleanup = doc.Range(0, 4);
            var consistency = doc.Range(5, 9);
            var author = doc.Range(10, 14);
            var other = doc.Range(15, 19);
            var changed = doc.Range(20, 24);
            string first = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), "cleanup");
            string second = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), "consistency");
            string recolored = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), "consistency");
            string thirdParty = "mg_usr_" + Guid.NewGuid().ToString("N");
            doc.Bookmarks.Add(first, cleanup);
            doc.Bookmarks.Add(second, consistency);
            doc.Bookmarks.Add(recolored, changed);
            doc.Bookmarks.Add("mg_cle_keep", author);
            doc.Bookmarks.Add(thirdParty, other);
            ShadingManager.ApplyFadedShading(cleanup, "cleanup", true);
            ShadingManager.ApplyActiveShading(consistency, "consistency", true);
            var authorColor = cleanup.Shading.BackgroundPatternColor;
            var consistencyColor = consistency.Shading.BackgroundPatternColor;
            AssertTrue(authorColor != Word.WdColor.wdColorAutomatic && consistencyColor != Word.WdColor.wdColorAutomatic,
                "missing marker colors");
            author.Shading.BackgroundPatternColor = authorColor;
            other.Shading.BackgroundPatternColor = consistencyColor;
            changed.Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
            consistency.HighlightColorIndex = Word.WdColorIndex.wdYellow;

            ShadingManager.ClearModuleShading(doc, "cleanup");
            AssertTrue(!doc.Bookmarks.Exists(first) && doc.Bookmarks.Exists(second) &&
                cleanup.Shading.BackgroundPatternColor == Word.WdColor.wdColorAutomatic &&
                consistency.Shading.BackgroundPatternColor == consistencyColor, "module cleanup crossed module boundaries");
            RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(doc, "all", CancellationToken.None));
            AssertTrue(!doc.Bookmarks.Exists(second) && !doc.Bookmarks.Exists(recolored) &&
                consistency.Shading.BackgroundPatternColor == Word.WdColor.wdColorAutomatic, "new module markers survived cleanup");
            AssertTrue(doc.Bookmarks.Exists("mg_cle_keep") && doc.Bookmarks.Exists(thirdParty) &&
                author.Shading.BackgroundPatternColor == authorColor && other.Shading.BackgroundPatternColor == consistencyColor &&
                consistency.HighlightColorIndex == Word.WdColorIndex.wdYellow &&
                changed.Shading.BackgroundPatternColor == Word.WdColor.wdColorRed, "author markings or unrelated bookmarks lost");
            AssertEqual(original + "\r", doc.Content.Text, "cleanup changed manuscript text");
        }
    }
}

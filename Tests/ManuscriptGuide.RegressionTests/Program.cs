using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static class Program
    {
        private static int failures;

        [STAThread]
        private static int Main(string[] args)
        {
            Run("Protected ranges are skipped without copying", TestProtectedRangeEnumeration);
            Run("All-protected documents do not fall back to full text", TestAllProtectedEnumeration);
            Run("Mutation plan is descending and overlap-safe", TestMutationPlan);
            Run("Subscript conversion remains reversible", TestSubscriptConversion);
            Run("Protected range lookup remains logarithmic and correct", TestProtectedRangeLookup);
            Run("Multi-pattern matcher is linear and bounded", TestMultiPatternMatcher);
            Run("Scanner corpus", TestScannerCorpus);
            Run("Rule recommendations remain safe", TestRuleRecommendations);
            Run("Scientific identifiers and abbreviations", TestScientificLabels);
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
                Run("Word sparse and full format indexes agree", TestSparseFormatting);
                Run("Word formatted manuscript scan", TestWordFullScan);
                Run("Word native-subscript shading cleanup", TestWordShadingCleanup);
                Run("Word native unit exponent formatting", TestWordNativeUnitExponentFormatting);
                Run("Word bookmark batch cleanup remains responsive", TestWordBookmarkBatchCleanup);
            }

            Console.WriteLine(failures == 0
                ? "PASS: all regression checks completed."
                : "FAIL: " + failures + " regression check(s) failed.");
            return failures == 0 ? 0 : 1;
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
                var watch = Stopwatch.StartNew();
                long last = 0, maxGap = 0;
                int beats = 0;
                var timer = new System.Windows.Threading.DispatcherTimer(System.Windows.Threading.DispatcherPriority.Input)
                    { Interval = TimeSpan.FromMilliseconds(25) };
                timer.Tick += (s, e) => { long now = watch.ElapsedMilliseconds; maxGap = Math.Max(maxGap, now - last); last = now; beats++; };
                ScanResult result = null;
                timer.Start();
                try
                {
                    RunDispatcherOperation(async () =>
                    {
                        result = await ScannerOrchestrator.ScanAsync(doc, "all", null, null, System.Threading.CancellationToken.None);
                    });
                }
                finally { timer.Stop(); }
                maxGap = Math.Max(maxGap, watch.ElapsedMilliseconds - last);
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

                AddSubscriptMarker(document, 0, 4, "mg_sub_regression1");
                AddSubscriptMarker(document, 9, 13, "mg_sub_regression2");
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
                    document.Bookmarks.Add("mg_sub_perf_" + i.ToString("D4"), range);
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

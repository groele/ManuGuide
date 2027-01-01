using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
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
                AssertTrue(DiagnosticRuleRegistry.Find("global", "recover_orphan_shading") == null, "unsafe colour-based cleanup exposed");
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
    }
}

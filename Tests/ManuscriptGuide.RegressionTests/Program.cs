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
            Run("Scanner corpus", TestScannerCorpus);
            Run("Large-document bounded benchmark", TestLargeDocumentBenchmark);
            if (args.Any(value => string.Equals(value, "--word", StringComparison.OrdinalIgnoreCase)))
            {
                Run("Word native-subscript shading cleanup", TestWordShadingCleanup);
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

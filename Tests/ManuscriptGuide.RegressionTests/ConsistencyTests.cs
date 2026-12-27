using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunConsistencyTests()
        {
            Run("Caption series, bilingual pairs, panels and ranges", TestCaptionSeries);
            Run("Caption gaps, duplicate numbers and missing references stay manual", TestCaptionWarnings);
            Run("Draft markers, cancellation and independent consistency switches", TestConsistencyControls);
            Run("Protected fields cannot create spurious caption warnings", TestProtectedCaptions);
            Run("Caption evidence stops at bibliography and stays bounded in long prose", TestCaptionEvidence);
            Run("Visible bilingual Word errors respect protected field boundaries", TestBrokenCrossReferences);
            Run("Paired punctuation respects prose, intervals, abbreviations and lists", TestPairedMarks);
            Run("Proofreading rules share result budgets and cancellation", TestProofingLimits);
        }

        private static List<IssueItem> Consistency(string text, params string[] disabled)
        {
            var settings = new PluginSettings();
            foreach (string key in disabled) settings.EnabledRules["consistency." + key] = false;
            using (SettingsManager.UseReadSnapshot(settings))
                return IssueMetadataService.EnrichAll(ScanText("consistency", text));
        }

        private static void TestBrokenCrossReferences()
        {
            const string text = "错误!未找到引用源。  错误！ 未定义书签。  错误！书签未定义\r" +
                "See Error! Reference source not found. Also ERROR!\u00A0Bookmark not defined.\r" +
                "Normal text: reference source not found. NoError! Bookmark not defined. Error! Reference\rsource not found.";
            var issues = Consistency(text);
            AssertTrue(issues.Count == 5 && issues.All(i => i.RuleId == "consistency.broken_cross_reference" &&
                i.OriginalText == text.Substring(i.Start, i.End - i.Start) && !i.CanAutoFix &&
                i.RecommendFix == i.OriginalText && DiagnosticRuleRegistry.FindByKey(i.RuleId).AutoFixPolicy == AutoFixPolicy.ManualOnly),
                "visible broken-reference markers, offsets or write policy");
            AssertEqual(0, Consistency(text, "broken_cross_reference").Count, "broken-reference switch ignored");

            const string left = "The sample (see ";
            const string middle = "Error! Bookmark not defined.";
            const string right = ") is stable.\r一个可核对的正文段落（缺少结尾。";
            string masked = left + middle + right;
            var snapshot = CreateSnapshot(masked,
                new SnapshotTextSpan { Start = 0, End = left.Length },
                new SnapshotTextSpan { Start = left.Length + middle.Length, End = masked.Length });
            snapshot.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange>
            {
                new ProtectedTextRange { Start = left.Length, End = left.Length + middle.Length, Source = "word-field" }
            });
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (DocumentScanContext.Begin(null, snapshot))
            {
                var results = new ManuscriptConsistencyScanner().Scan(null);
                AssertTrue(results.Count == 1 && results[0].OriginalText == "（" && results[0].Start == masked.IndexOf('（'),
                    "protected field was reported or split a pair, or a complete paragraph was skipped");
            }
            const string last = "最后一段［未结束。\r";
            var beforeRefs = CreateSnapshot(last + "参考文献\r错误！未定义书签。",
                new SnapshotTextSpan { Start = 0, End = last.Length });
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (DocumentScanContext.Begin(null, beforeRefs))
            {
                var results = new ManuscriptConsistencyScanner().Scan(null);
                AssertTrue(results.Count == 1 && results[0].OriginalText == "［", "lost opener before bibliography");
            }
        }

        private static void TestPairedMarks()
        {
            const string good = "The authors’ paper isn't O’Brien’s “first” result. See ‘discussion’ and \"low T\".\r" +
                "图中的【数据（来自样品 A）】与「信号『甲』」相符。见《方法》。\r" +
                "We used [0, 1) and (a, b], 95% CI [−1.2, 4.5) and 6\" samples.\r" +
                "a) Results\rii) Methods\r3）样品制备\r(A) First (cf. Fig. 1a [control]).\r" +
                "“An extended quotation\r“continues here.”\r括号（分段开始\r直到这里才结束）。\r" +
                "x = [0 + a) / 2\rExample $\\left( x$ is symbolic.";
            AssertEqual(0, Consistency(good).Count, "valid prose, intervals, lists or mathematical notation flagged");

            foreach (var row in new[] {
                new[] { "The device (at room temperature.", "(" },
                new[] { "其中“光谱特征没有结束引号。", "“" },
                new[] { "误配的（右括号)。", ")" },
                new[] { "Nested ([part) text].", ")" },
                new[] { "Text】 has no opening bracket.", "】" },
                new[] { "A \"quoted phrase without its end.", "\"" },
                new[] { "The middle of the sentence” is not paired.", "”" }
            })
            {
                var items = Consistency(row[0]);
                AssertTrue(items.Count == 1 && items[0].RuleId == "consistency.unpaired_marks" &&
                    items[0].Start == row[0].IndexOf(row[1], StringComparison.Ordinal) &&
                    items[0].OriginalText == row[1] && items[0].RecommendFix == row[1] && !items[0].CanAutoFix,
                    "wrong mark or cascading warnings for " + row[0]);
            }
            AssertEqual(0, Consistency("Here (unfinished.", "unpaired_marks").Count, "paired-mark switch ignored");
        }

        private static void TestProofingLimits()
        {
            string text = string.Concat(Enumerable.Repeat("Error! Bookmark not defined. Unmatched) mark.\r", 615));
            var snapshot = CreateSnapshot(text, new SnapshotTextSpan { Start = 0, End = text.Length });
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (var context = DocumentScanContext.Begin(null, snapshot))
            {
                var items = new ManuscriptConsistencyScanner().Scan(null);
                AssertTrue(items.Count(i => i.Subtype == "broken_cross_reference") == 500 &&
                    items.Count(i => i.Subtype == "unpaired_marks") == 500 && context.SuppressedIssueCount == 230,
                    "manual proofing findings must share the existing per-rule budget");
            }
            using (var cancel = new CancellationTokenSource())
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (DocumentScanContext.Begin(null, snapshot, cancel.Token))
            {
                cancel.Cancel();
                try { new ManuscriptConsistencyScanner().Scan(null); }
                catch (OperationCanceledException) { return; }
                throw new InvalidOperationException("cancelled proofreading scan did not stop");
            }
        }

        private static void TestCaptionSeries()
        {
            var text = "Figure 1 shows the sample. See Figs. 1a–3 and Figure 2(b).\r" +
                "见表1、2和3，以及补充图1和图S2。 See Supplementary Tables 1, 2, and 3.\r" +
                "Figure 1. Material\r图 1：材料\rFig.\u00A02 | Spectra\rFigure 3: Device\r" +
                "表1：结构\r表2\t元素\r表 3　厚度\r" +
                "Supplementary Figure 1. More\rFig. S2. Extra\r" +
                "Table S1. A\rSupplementary Table S2: B\r附表3：数据\r";
            AssertEqual(0, Consistency(text).Count, "valid mixed English and Chinese references");
            AssertEqual(0, Consistency("See Figures 2 and 6, Table S1 and Supplementary Fig. 4.").Count,
                "captions may be supplied separately");
            AssertEqual(0, Consistency("Figure 5: Standalone\rFigure 6. Continued\r").Count,
                "standalone legend list cannot establish body omissions");
            AssertEqual(0, Consistency("Figure 1 shows the result in Fig. 3.2.\rFigure 1. Curve").Count,
                "chapter number or paragraph-initial reference was treated as a caption");
            AssertEqual(0, Consistency("As shown in Fig. 1, 300 K was reached.\rFigure 1. Heating").Count,
                "a measurement following a citation was treated as a figure number");
            AssertEqual(0, Consistency("See Figs. 1a–c and 2, and Tables 1 to 3.\r" +
                "Fig. 1: A\rFig. 2. B\rTable 1. C\rTable 2: D\rTable 3. E\r").Count,
                "panel ranges or spelled-out ranges were truncated");
            var mixed = Consistency("图 1 显示了样品结构。\rFigure 1 shows the device.\r" +
                "图 1 样品结构\rFigure 1. Structure\r图 2 光谱\rFigure 2: Spectra\r");
            AssertTrue(mixed.Count == 1 && mixed[0].Subtype == "uncited_caption" && mixed[0].OriginalText == "图 2",
                "bilingual unpunctuated caption or sentence was misclassified");
        }

        private static void TestCaptionWarnings()
        {
            const string text = "See Fig. 1 and Fig. 4. Fig. 4 is cited twice.\r" +
                "Figure 1. First\rFigure 3. Third\rFigure 3. Duplicate\r" +
                "Table 2: First table\rTable 1: Other table\r";
            var issues = Consistency(text);
            AssertEqual(1, issues.Count(i => i.Subtype == "duplicate_caption"), "duplicate caption count");
            AssertEqual(2, issues.Count(i => i.Subtype == "caption_sequence"), "gap and reverse order");
            AssertEqual(1, issues.Count(i => i.Subtype == "uncited_caption"), "uncited figure count");
            var missing = issues.Single(i => i.Subtype == "missing_caption");
            AssertEqual("Fig. 4", missing.OriginalText, "wrong missing figure");
            AssertEqual(text.IndexOf("Fig. 4", StringComparison.Ordinal), missing.Start, "first citation offset");
            AssertTrue(issues.All(i => !i.CanAutoFix && i.OriginalText == i.RecommendFix &&
                i.OriginalText == text.Substring(i.Start, i.End - i.Start) &&
                DiagnosticRuleRegistry.FindByKey(i.RuleId)?.AutoFixPolicy == AutoFixPolicy.ManualOnly),
                "consistency findings need exact coordinates and a manual-only rule");

            var range = Consistency("See Figs. 1–3.\rFigure 1. A\rFigure 3. B\r")
                .Single(i => i.Subtype == "missing_caption");
            AssertTrue(range.Desc.Contains("2") && range.OriginalText == "Figs. 1–3",
                "a missing inner label should locate the typed range, not an invented number");
            AssertTrue(!Consistency(text, "caption_sequence", "missing_caption")
                .Any(i => i.Subtype == "caption_sequence" || i.Subtype == "missing_caption"),
                "individual caption switches ignored");
        }

        private static void TestConsistencyControls()
        {
            string text = "TODO FIXME TBD 【待补充】 [REF] [citation needed] [??] TODOLIST xTBD _FIXME";
            var markers = Consistency(text);
            AssertTrue(markers.Count == 7 && markers.All(i => i.Subtype == "draft_placeholder" && !i.CanAutoFix),
                "draft marker boundaries or policy");
            AssertEqual(0, Consistency(text, "draft_placeholder").Count, "draft switch ignored");
            AssertEqual(500, Consistency(string.Concat(Enumerable.Repeat("TODO ", 650))).Count, "rule budget");
            var snapshot = CreateSnapshot(text, new SnapshotTextSpan { Start = 0, End = text.Length });
            using (var cancellation = new CancellationTokenSource())
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (DocumentScanContext.Begin(null, snapshot, cancellation.Token))
            {
                cancellation.Cancel();
                try { new ManuscriptConsistencyScanner().Scan(null); }
                catch (OperationCanceledException) { return; }
                throw new InvalidOperationException("cancelled consistency scan continued");
            }
        }

        private static void TestProtectedCaptions()
        {
            const string a = "See Fig. 1, Fig. 2 and ";
            const string b = ".\rFigure 1. A\rFigure ";
            const string c = ". B\rFigure 3. C\r";
            const string mask = "\u0001\u0001\u0001\u0001";
            string text = a + mask + b + mask + c + "References\r[REF] Fig. 4. Footnote";
            int middle = a.Length + mask.Length, end = middle + b.Length + mask.Length;
            var snapshot = CreateSnapshot(text,
                new SnapshotTextSpan { Start = 0, End = a.Length },
                new SnapshotTextSpan { Start = middle, End = middle + b.Length },
                new SnapshotTextSpan { Start = end, End = end + c.Length });
            snapshot.SourceText = a + "Fig. 3" + b + "2" + c + "References\r[REF] Fig. 4. Footnote";
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (DocumentScanContext.Begin(null, snapshot))
                AssertEqual(0, new ManuscriptConsistencyScanner().Scan(null).Count,
                    "masked SEQ or REF results caused false gaps, or protected text leaked");
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (DocumentScanContext.Begin(null, CreateSnapshot("TODO\rFigure 1. A\rFigure 1. B")))
                AssertEqual(0, new ManuscriptConsistencyScanner().Scan(null).Count, "all-protected text was indexed");
        }

        private static void TestCaptionEvidence()
        {
            const string sentence = "See Fig. 1. ";
            const string mask = "\u0001\u0001\u0001";
            const string captions = "\rFigure 1: First\rFigure 2. Other\r";
            const string refs = "References\rGray, A. Image reconstruction in Fig. 2. [REF]\r";
            string text = sentence + mask + captions + refs;
            int end = text.Length - refs.Length;
            var snapshot = CreateSnapshot(text,
                new SnapshotTextSpan { Start = 0, End = sentence.Length },
                new SnapshotTextSpan { Start = sentence.Length + mask.Length, End = end });
            snapshot.SourceText = sentence + "[12]" + captions + refs;
            snapshot.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange>
            {
                new ProtectedTextRange { Start = sentence.Length, End = sentence.Length + mask.Length, Source = "word-field" },
                new ProtectedTextRange { Start = end, End = text.Length, Source = "references-heading" }
            });
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            using (DocumentScanContext.Begin(null, snapshot))
            {
                var items = new ManuscriptConsistencyScanner().Scan(null);
                AssertTrue(items.Count == 1 && items[0].Subtype == "uncited_caption" &&
                    items[0].OriginalText == "Figure 2", "a citation in the bibliography suppressed a valid warning");
            }

            string prose = string.Concat(Enumerable.Repeat("Figure 1 shows the result. See Fig. 1a and Table S1.\r", 18000))
                + "Figure 1. Sample\rSupplementary Table 1: Values\r";
            var watch = System.Diagnostics.Stopwatch.StartNew();
            AssertEqual(0, Consistency(prose).Count, "long prose generated false duplicates");
            Console.WriteLine("      caption index, " + prose.Length + " characters: " + watch.ElapsedMilliseconds + " ms");
        }
    }
}

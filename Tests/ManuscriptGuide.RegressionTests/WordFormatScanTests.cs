using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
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
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private sealed class ReductionProbe : IProgress<IReadOnlyList<IssueItem>>
        {
            internal readonly List<IssueItem> Rows = new List<IssueItem>();
            internal CancellationTokenSource Cancel;
            public void Report(IReadOnlyList<IssueItem> rows)
            {
                lock (Rows) Rows.AddRange(rows);
                Cancel?.Cancel();
            }
        }

        // Exercise the real reservation path with deterministic counts, including
        // one module that fails after reserving a position but before returning it.
        private sealed class ReductionScanner : ISpecializedScanner
        {
            public string ModuleType { get; }
            private readonly int count;
            internal DocumentScanContext Context;
            internal ReductionScanner(string module, int count) { ModuleType = module; this.count = count; }

            public List<IssueItem> Scan(Word.Document doc)
            {
                Context = DocumentScanContext.Current;
                var rows = new List<IssueItem>();
                for (int i = 0; i < Math.Abs(count); ++i)
                {
                    DocumentScanContext.CheckCancellation();
                    var row = IssueMatchFactory.Create(null, Context.RawText, ModuleType,
                        "r" + (i / 500), i, 1, "x", "y", "test");
                    if (row != null) rows.Add(row);
                }
                if (count < 0) throw new InvalidOperationException("deliberate scanner failure");
                return rows;
            }
        }

        private static void RunDeterministicScanTests()
        {
            Run("Parallel scanner budgets are repeatable and respect registry order", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    string text = string.Concat(Enumerable.Repeat("300K  test，foo. ", 150));
                    var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                    var modules = new List<ISpecializedScanner> {
                        new DataValueScanner(), new ManuscriptCleanupScanner(), new PunctuationScanner() };
                    string[] expected = null;
                    foreach (int workers in new[] { 1, 2, 3, 3, 2, 1 })
                    {
                        modules.Reverse();
                        var preview = new ReductionProbe();
                        var result = new ScanReduction(modules, 4800, preview, CancellationToken.None);
                        result.RunAsync(snap, modules, null, null, true, workers).GetAwaiter().GetResult();
                        AssertTrue(result.Failed.Count == 0 && result.Issues.Count == 200 && result.Suppressed == 250 &&
                            result.Issues.Count(x => x.Type == "punc") == 67 &&
                            result.Issues.Count(x => x.Type == "data") == 67 &&
                            result.Issues.Count(x => x.Type == "cleanup") == 66, "scheduler decided the remainder");
                        var actual = result.Issues.Select(Key).ToArray();
                        if (expected == null) expected = actual;
                        AssertTrue(expected.SequenceEqual(actual), "different ordered results for identical text");
                        CheckPublished(result, preview);
                    }
                }
            });

            Run("Cold and warm scans share a bounded reduction and isolated contexts", () =>
            {
                string text = new string('x', 2300);
                var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                var modules = new List<ISpecializedScanner> {
                    new ReductionScanner("d", 1900), new ReductionScanner("b", 2050),
                    new ReductionScanner("a", 2200), new ReductionScanner("c", 1) };
                var early = modules.Take(2).ToList();
                var late = modules.Skip(2).ToList();
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                using (var outer = DocumentScanContext.Begin(null, snap))
                {
                    var preview = new ReductionProbe();
                    var cold = new ScanReduction(modules, 0, preview, CancellationToken.None);
                    cold.RunAsync(snap.WithoutFormatting(), early, null, null, false, 2).GetAwaiter().GetResult();
                    AssertTrue(preview.Rows.Count == 2500 && cold.Issues.Count == 0, "premature or excessive publication");
                    cold.RunAsync(snap, late, null, null, true, 1).GetAwaiter().GetResult();
                    AssertTrue(cold.Issues.Count == 5000 && cold.Suppressed == 1151 && cold.Failed.Count == 0 &&
                        cold.Issues.Count(x => x.Type == "a") == 1667 && cold.Issues.Count(x => x.Type == "b") == 1666 &&
                        cold.Issues.Count(x => x.Type == "c") == 1 && cold.Issues.Count(x => x.Type == "d") == 1666,
                        "unused slots were not redistributed or overflow was counted twice");
                    AssertTrue(modules.Cast<ReductionScanner>().Select(m => m.Context).Distinct().Count() == 4 &&
                        ReferenceEquals(DocumentScanContext.Current, outer) && outer.SuppressedIssueCount == 0,
                        "scanner contexts leaked across modules or to the caller");
                    CheckPublished(cold, preview);
                    modules.Reverse();
                    var warm = new ScanReduction(modules, 0, null, CancellationToken.None);
                    warm.RunAsync(snap, modules, null, null, true, 3).GetAwaiter().GetResult();
                    AssertTrue(cold.Issues.Select(Key).SequenceEqual(warm.Issues.Select(Key)) &&
                        cold.Suppressed == warm.Suppressed, "font cache state changed the selected findings");
                }
            });

            Run("Failures, exhausted capacity and cancelled previews cannot leak partial results", () =>
            {
                var snap = CreateSnapshot("xxxxx", new SnapshotTextSpan { End = 5 });
                var modules = new List<ISpecializedScanner> {
                    new ReductionScanner("failed", -1), new ReductionScanner("good", 5) };
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var preview = new ReductionProbe();
                    var result = new ScanReduction(modules, 4999, preview, CancellationToken.None);
                    result.RunAsync(snap, modules, null, null, true, 1).GetAwaiter().GetResult();
                    AssertTrue(result.Failed.SequenceEqual(new[] { "failed" }) &&
                        result.Issues.Single().Type == "good" && result.Suppressed == 4, "failed reservation lost a valid result");
                    CheckPublished(result, preview);
                    modules.RemoveAt(0);
                    var empty = new ScanReduction(modules, 5000, null, CancellationToken.None);
                    empty.RunAsync(snap, modules, new ReviewScope(1, 4), null, true).GetAwaiter().GetResult();
                    AssertTrue(empty.Issues.Count == 0 && empty.Suppressed == 3, "zero capacity or scope mismatch");
                    using (var cts = new CancellationTokenSource())
                    {
                        var probe = new ReductionProbe { Cancel = cts };
                        var cancelled = new ScanReduction(modules, 0, probe, cts.Token);
                        try { cancelled.RunAsync(snap, modules, null, null, true).GetAwaiter().GetResult(); }
                        catch (OperationCanceledException) when (cts.IsCancellationRequested)
                        {
                            AssertTrue(cancelled.Issues.Count == 0 && probe.Rows.Count == 5, "cancelled result was finalized");
                            return;
                        }
                        throw new InvalidOperationException("cancellation after preview ignored");
                    }
                }
            });
        }

        private static void CheckPublished(ScanReduction result, ReductionProbe preview)
        {
            AssertTrue(preview.Rows.Count == result.Issues.Count &&
                new HashSet<IssueItem>(preview.Rows).SetEquals(result.Issues),
                "preview repeated or exposed discarded findings");
        }
    }
}

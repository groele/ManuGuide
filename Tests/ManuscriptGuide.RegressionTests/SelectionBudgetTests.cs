using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSelectionBudgetTests()
        {
            Run("Selection bypasses hundreds of earlier matches without truncating full scans", TestSelectionBudget);
            Run("Scoped budgets retain crossing conflicts, exclude touching ranges and respect remaining capacity", TestSelectionEdges);
            Run("Scoped casing retains whole-document frequencies and late minority positions", TestSelectionCasingBudget);
        }

        private static void TestSelectionBudget()
        {
            string text = string.Concat(Enumerable.Repeat("300K ", 550)) + "300K";
            var snapshot = CreateSnapshot(text, new SnapshotTextSpan { Start = 0, End = text.Length });
            snapshot.ContentStart = 17;
            snapshot.ContentEnd = snapshot.ContentStart + text.Length;
            var scope = new ReviewScope(text.Length - 4, text.Length);

            // Exercise the same Task.Run / Parallel.ForEach path as live scans, without Word.
            // Older diagnostic tools bind by method name and positional parameter count.
            const BindingFlags flags = BindingFlags.Static | BindingFlags.NonPublic;
            var owner = typeof(ScannerOrchestrator);
            var legacy = owner.GetMethod("ScanBatchAsync", flags);
            var scoped = owner.GetMethod("ScanScopedBatchAsync", flags);
            AssertTrue(owner.GetMethod("ScanAsync")?.GetParameters().Length == 5 &&
                legacy?.GetParameters().Length == 5 && scoped?.GetParameters().Length == 6,
                "scan entry point changed");
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                var modules = new List<ISpecializedScanner> { new DataValueScanner(), new PunctuationScanner() };
                object[] args = { snapshot, modules, 0, null, CancellationToken.None };
                var selected = InvokeBatch(scoped, args.Concat(new object[] { scope }).ToArray(), 0);
                AssertTrue(selected.Count == 1 && selected[0].Start == scope.Start &&
                    selected[0].End == scope.End && selected[0].OriginalText == "300K",
                    "out-of-scope matches consumed the budget or shifted snapshot offsets");
                var full = InvokeBatch(legacy, args, 51);
                AssertTrue(full.Count == 500 && full.All(i => i.End <= scope.Start),
                    "scope leaked into a subsequent full-document batch");
                var none = InvokeBatch(scoped, args.Concat(new object[] { null }).ToArray(), 51);
                AssertTrue(none.Select(i => i.Start).SequenceEqual(full.Select(i => i.Start)),
                    "null scope changed the original batch");
            }

            List<IssueItem> InvokeBatch(MethodInfo method, object[] arguments, int omitted)
            {
                var running = (Task)method.Invoke(null, arguments);
                running.GetAwaiter().GetResult();
                var batch = running.GetType().GetProperty("Result").GetValue(running);
                AssertEqual(omitted, (int)batch.GetType().GetField("Suppressed").GetValue(batch),
                    "incorrect result budget");
                return (List<IssueItem>)batch.GetType().GetField("Issues").GetValue(batch);
            }
        }

        private static void TestSelectionEdges()
        {
            var snapshot = CreateSnapshot("abcdefghijklmn", new SnapshotTextSpan { Start = 0, End = 14 });
            var scope = new ReviewScope(5, 10);
            using (var context = DocumentScanContext.BeginScopedBatch(snapshot, CancellationToken.None, 0, scope))
            {
                bool Reserve(int start, int end) =>
                    DocumentScanContext.TryReserveIssue("data", "ValueUnitSpacing", start, end, "x", out _);
                AssertTrue(!Reserve(0, 5) && !Reserve(10, 14) && !Reserve(6, 6), "touching or empty candidate kept");
                AssertTrue(Reserve(4, 6) && Reserve(5, 10) && Reserve(9, 11) && Reserve(0, 14),
                    "boundary-crossing conflict lost");
                AssertTrue(!Reserve(5, 10) && context.SuppressedIssueCount == 0, "duplicate charged to budget");
            }
            using (var context = DocumentScanContext.BeginScopedBatch(snapshot, CancellationToken.None,
                DocumentScanContext.MaxIssuesPerScan - 1, scope))
            {
                AssertTrue(DocumentScanContext.TryReserveIssue("data", "ValueUnitSpacing", 5, 6, "x", out _) &&
                    !DocumentScanContext.TryReserveIssue("data", "ValueUnitSpacing", 10, 12, "x", out bool outside) && !outside &&
                    !DocumentScanContext.TryReserveIssue("data", "ValueUnitSpacing", 6, 7, "x", out bool inside) && inside &&
                    context.SuppressedIssueCount == 1, "remaining batch capacity or omission count");
            }
            bool rejected = false;
            try
            {
                using (DocumentScanContext.BeginScopedBatch(snapshot, CancellationToken.None, 0, new ReviewScope(5, 15))) { }
            }
            catch (InvalidOperationException) { rejected = true; }
            AssertTrue(rejected && DocumentScanContext.Current == null, "stale scope accepted or leaked");
        }

        private static void TestSelectionCasingBudget()
        {
            string prefix = "Lead " + string.Concat(Enumerable.Repeat("alpha ", 1600));
            string text = prefix + string.Concat(Enumerable.Repeat("Alpha ", 601));
            var snapshot = CreateSnapshot(text, new SnapshotTextSpan { Start = 0, End = text.Length });
            using (SettingsManager.UseReadSnapshot(new PluginSettings { CasingRatioThreshold = 70 }))
            {
                var last = new ReviewScope(text.Length - 6, text.Length - 1);
                using (var context = DocumentScanContext.BeginScopedBatch(snapshot, CancellationToken.None, 0, last))
                {
                    var issue = new CapitalizationScanner().Scan(null).Single(i => i.Subtype == "CasingInconsistency");
                    AssertTrue(issue.Start == last.Start && issue.RecommendFix == "alpha" &&
                        context.SuppressedIssueCount == 0, "selection lost late casing minority or majority context");
                }
                using (var context = DocumentScanContext.BeginScopedBatch(snapshot, CancellationToken.None, 0,
                    new ReviewScope(prefix.Length, text.Length)))
                {
                    var issues = new CapitalizationScanner().Scan(null);
                    AssertTrue(issues.Count(i => i.Subtype == "CasingInconsistency") == 500 &&
                        context.SuppressedIssueCount == 101, "in-scope casing overflow was hidden");
                }
            }
        }
    }
}

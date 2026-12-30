using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Task = System.Threading.Tasks.Task;
using Step = Manuscript_guide.Services.WordScanTimings.Stage;

namespace Manuscript_guide.Services
{
    // Opt-in, STA-owned probe for the Word regression fixture. Only fixed phase IDs,
    // counts and timings are retained. Awaited stages include scheduler wait time.
    internal sealed class WordScanTimings
    {
        internal enum Stage
        {
            None, Dispatcher, Setup, Cache, ContentBounds, ContentText, SavedState, Fields, Protection,
            TextIndex, Scanners, FontPlan, Probe, Range, Font, FontValue, PairedValue, FindSetup, FindExecute,
            FindBounds, FindReset, Other, Workers, Revalidate, Publish, Count
        }

        private readonly int[] count = new int[(int)Stage.Count];
        private readonly long[] max = new long[(int)Stage.Count], at = new long[(int)Stage.Count];
        private readonly long origin = Stopwatch.GetTimestamp();
        private long started;
        private Stage current;

        internal void Mark(Stage next)
        {
            long now = Stopwatch.GetTimestamp();
            int i = (int)current;
            if (current != Stage.None)
            {
                count[i]++;
                if (now - started > max[i]) { max[i] = now - started; at[i] = started - origin; }
            }
            started = now;
            current = next;
        }

        internal int Calls(Stage stage) => count[(int)stage];

        internal string Summary()
        {
            long Ms(long ticks) => ticks * 1000 / Stopwatch.Frequency;
            var parts = new List<string>();
            for (int i = 1; i < count.Length; i++)
                if (count[i] != 0) parts.Add($"{(Stage)i}={count[i]}/{Ms(max[i])}@{Ms(at[i])}");
            return string.Join(" ", parts);
        }
    }

    public static class ScannerOrchestrator
    {
        public static Task<ScanResult> ScanAsync(
            Document doc,
            string moduleType,
            IProgress<int> progress,
            IProgress<IReadOnlyList<IssueItem>> issueProgress,
            CancellationToken cancellationToken) =>
            ScanScopedAsync(doc, moduleType, progress, issueProgress, cancellationToken, null);

        internal static Task<ScanResult> ScanScopedAsync(
            Document doc,
            string moduleType,
            IProgress<int> progress,
            IProgress<IReadOnlyList<IssueItem>> issueProgress,
            CancellationToken cancellationToken,
            ReviewScope scope) =>
            ScanCoreAsync(doc, moduleType, progress, issueProgress, cancellationToken, scope, null);

        internal static async Task<ScanResult> ScanCoreAsync(
            Document doc, string moduleType, IProgress<int> progress, IProgress<IReadOnlyList<IssueItem>> issueProgress,
            CancellationToken cancellationToken, ReviewScope scope, WordScanTimings timing)
        {
            cancellationToken.ThrowIfCancellationRequested();
            timing?.Mark(Step.Setup);
            var clock = Stopwatch.StartNew();
            var settings = SettingsManager.CreateReadSnapshot();
            string hash = DocumentStateManager.ComputeSettingsHash(settings);
            string module = (moduleType ?? string.Empty).ToLowerInvariant();
            if (doc == null) throw new ArgumentNullException(nameof(doc));
            if (module != "all" && module != DiagnosticModuleRegistry.Science &&
                DiagnosticModuleRegistry.Find(module)?.IncludeInFullScan != true)
                throw new ArgumentException("无法识别检测模块。", nameof(moduleType));
            var epoch = DocumentStateManager.GetScanEpoch(doc);
            using (SettingsManager.UseReadSnapshot(settings))
            {
                var required = DiagnosticModuleRegistry.GetRequiredSnapshotFeatures(module);
                progress?.Report(5);
                cancellationToken.ThrowIfCancellationRequested();
                var snapshotProgress = progress == null ? null : new SnapshotProgress(progress);
                timing?.Mark(Step.Cache);
                bool reuse = DocumentStateManager.TryGetReusableSnapshot(
                    doc, required, hash, out DocumentSnapshot snapshot, module, allowStructureOnly: true);
                cancellationToken.ThrowIfCancellationRequested();
                if (scope == null && reuse && (snapshot.Features & required) == required && DocumentStateManager.TryGetCachedIssues(
                    doc, module, snapshot, hash, out List<IssueItem> cached))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!ReferenceEquals(epoch, DocumentStateManager.GetScanEpoch(doc)))
                        throw new OperationCanceledException("文档状态已更新，请重新扫描。");
                    progress?.Report(100);
                    return new ScanResult
                    {
                        Snapshot = snapshot, Issues = cached, IsComplete = true,
                        UsedSnapshotCache = true, UsedResultCache = true,
                        SnapshotDuration = clock.Elapsed, TotalDuration = clock.Elapsed
                    };
                }

                if (!reuse)
                    snapshot = await DocumentSnapshotBuilder.ReadBaseAsync(
                        doc, required, snapshotProgress, cancellationToken, timing);
                var structureTime = clock.Elapsed;
                timing?.Mark(Step.Scanners);
                cancellationToken.ThrowIfCancellationRequested();

                var ready = new List<ISpecializedScanner>();
                var deferred = new List<ISpecializedScanner>();
                foreach (var definition in DiagnosticModuleRegistry.FullScanModules)
                {
                    if (!DiagnosticModuleRegistry.Includes(module, definition.ModuleType)) continue;
                    var needs = DiagnosticModuleRegistry.GetRequiredSnapshotFeatures(definition.ModuleType);
                    var group = (snapshot.Features & needs) == needs ? ready : deferred;
                    group.Add(definition.CreateScanner());
                }

                // Publish text diagnostics while the owning STA is still reading fonts.
                // Await both branches even when cancelled, so no worker outlives its scan.
                progress?.Report(32);
                var priority = JournalPrecedence.Create(snapshot, settings, cancellationToken);
                var modules = new List<ISpecializedScanner>(ready);
                modules.AddRange(deferred);
                var reduction = new ScanReduction(modules, 0, issueProgress, cancellationToken);
                var early = reduction.RunAsync(snapshot, ready, scope, priority, deferred.Count == 0);
                TimeSpan formattingTime = TimeSpan.Zero;
                if (deferred.Count > 0)
                {
                    async Task<DocumentSnapshot> ReadFormattingAsync()
                    {
                        var start = clock.Elapsed;
                        var formatted = await DocumentSnapshotBuilder.CompleteFormattingAsync(
                            doc, snapshot, required, module, snapshotProgress, cancellationToken, timing);
                        timing?.Mark(Step.Workers);
                        formattingTime = clock.Elapsed - start;
                        return formatted;
                    }
                    var formatting = ReadFormattingAsync();
                    await Task.WhenAll(early, formatting);
                    snapshot = await formatting;
                }
                else
                {
                    timing?.Mark(Step.Workers);
                    await early;
                }
                cancellationToken.ThrowIfCancellationRequested();
                progress?.Report(87);
                if (deferred.Count > 0)
                    await reduction.RunAsync(snapshot, deferred, scope, priority, true);
                cancellationToken.ThrowIfCancellationRequested();
                var issues = reduction.Issues;
                var failures = reduction.Failed;
                var warnings = new List<string>(snapshot.Warnings);
                int suppressed = reduction.Suppressed;
                progress?.Report(95);
                cancellationToken.ThrowIfCancellationRequested();
                timing?.Mark(Step.Revalidate);
                bool current = DocumentStateManager.IsSnapshotCurrent(doc, snapshot, out string reason);
                timing?.Mark(Step.Publish);
                if (!ReferenceEquals(epoch, DocumentStateManager.GetScanEpoch(doc)))
                {
                    // A concurrent close, edit or settings reset invalidated this read.
                    // Do not evict a newer scan's results or republish the old ones.
                    warnings.Add("扫描期间文档或设置已变化，请重新扫描。");
                    current = false;
                }
                else if (!current)
                {
                    warnings.Add(reason + "；结果已过期，请重新扫描。");
                    DocumentStateManager.InvalidateDocument(doc);
                }
                cancellationToken.ThrowIfCancellationRequested();
                bool complete = current && snapshot.IsComplete && failures.Count == 0;
                if (complete && (!reuse || deferred.Count > 0))
                    DocumentStateManager.StoreSnapshot(doc, snapshot, hash, epoch);
                if (scope == null && complete && suppressed == 0)
                    DocumentStateManager.StoreIssues(doc, module, snapshot, hash, issues);
                cancellationToken.ThrowIfCancellationRequested();
                if (complete && !ReferenceEquals(epoch, DocumentStateManager.GetScanEpoch(doc)))
                {
                    warnings.Add("扫描期间文档或设置已变化，请重新扫描。");
                    complete = false;
                }
                progress?.Report(100);
                return new ScanResult
                {
                    Snapshot = snapshot, Issues = issues, FailedModules = failures, Warnings = warnings,
                    IsComplete = complete, UsedSnapshotCache = reuse,
                    WasTruncated = suppressed > 0, SuppressedIssueCount = suppressed,
                    StructureDuration = structureTime, FormattingDuration = formattingTime,
                    SnapshotDuration = structureTime + formattingTime,
                    ScanDuration = reduction.Duration, TotalDuration = clock.Elapsed
                };
            }
        }

        // The caller's own IProgress performs any desired dispatch. A second
        // Progress<T> hop could deliver an old stage after completion/cancellation.
        private sealed class SnapshotProgress : IProgress<int>
        {
            private readonly IProgress<int> sink;
            private int last = 5;

            public SnapshotProgress(IProgress<int> sink) { this.sink = sink; }

            public void Report(int value)
            {
                int mapped = 5 + value * 80 / 100;
                if (mapped <= last) return;
                last = mapped;
                sink.Report(mapped);
            }
        }

        // The legacy entry points exercise the same reduction as live scans.
        private static Task<ScanReduction> ScanBatchAsync(DocumentSnapshot snapshot,
            List<ISpecializedScanner> scanners, int used, IProgress<IReadOnlyList<IssueItem>> progress,
            CancellationToken token) => ScanScopedBatchAsync(snapshot, scanners, used, progress, token, null);

        private static async Task<ScanReduction> ScanScopedBatchAsync(DocumentSnapshot snapshot,
            List<ISpecializedScanner> scanners, int used, IProgress<IReadOnlyList<IssueItem>> progress,
            CancellationToken token, ReviewScope scope)
        {
            var result = new ScanReduction(scanners, used, progress, token);
            var priority = JournalPrecedence.Create(snapshot, SettingsManager.Current, token);
            await result.RunAsync(snapshot, scanners, scope, priority, true).ConfigureAwait(false);
            return result;
        }
    }
}

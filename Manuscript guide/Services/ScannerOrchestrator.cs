using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Task = System.Threading.Tasks.Task;

namespace Manuscript_guide.Services
{
    public static class ScannerOrchestrator
    {
        public static async Task<ScanResult> ScanAsync(
            Document doc,
            string moduleType,
            IProgress<int> progress,
            IProgress<IReadOnlyList<IssueItem>> issueProgress,
            CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var clock = Stopwatch.StartNew();
            var settings = SettingsManager.CreateReadSnapshot();
            string hash = DocumentStateManager.ComputeSettingsHash(settings);
            string module = (moduleType ?? string.Empty).ToLowerInvariant();
            if (doc == null) throw new ArgumentNullException(nameof(doc));
            if (module != "all" && DiagnosticModuleRegistry.Find(module)?.IncludeInFullScan != true)
                throw new ArgumentException("无法识别检测模块。", nameof(moduleType));
            var epoch = DocumentStateManager.GetScanEpoch(doc);
            using (SettingsManager.UseReadSnapshot(settings))
            {
                var required = DiagnosticModuleRegistry.GetRequiredSnapshotFeatures(module);
                progress?.Report(5);
                cancellationToken.ThrowIfCancellationRequested();
                var snapshotProgress = progress == null ? null : new SnapshotProgress(progress);
                bool reuse = DocumentStateManager.TryGetReusableSnapshot(
                    doc, required, hash, out DocumentSnapshot snapshot, module, allowStructureOnly: true);
                cancellationToken.ThrowIfCancellationRequested();
                if (reuse && (snapshot.Features & required) == required && DocumentStateManager.TryGetCachedIssues(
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
                        doc, required, snapshotProgress, cancellationToken);
                var structureTime = clock.Elapsed;
                cancellationToken.ThrowIfCancellationRequested();

                var ready = new List<ISpecializedScanner>();
                var deferred = new List<ISpecializedScanner>();
                foreach (var definition in DiagnosticModuleRegistry.FullScanModules)
                {
                    if (module != "all" && module != definition.ModuleType) continue;
                    var needs = DiagnosticModuleRegistry.GetRequiredSnapshotFeatures(definition.ModuleType);
                    var group = (snapshot.Features & needs) == needs ? ready : deferred;
                    group.Add(definition.CreateScanner());
                }

                // Publish text diagnostics while the owning STA is still reading fonts.
                // Await both branches even when cancelled, so no worker outlives its scan.
                progress?.Report(32);
                var early = ScanBatchAsync(snapshot, ready, 0, issueProgress, cancellationToken);
                TimeSpan formattingTime = TimeSpan.Zero;
                if (deferred.Count > 0)
                {
                    async Task<DocumentSnapshot> ReadFormattingAsync()
                    {
                        var start = clock.Elapsed;
                        var formatted = await DocumentSnapshotBuilder.CompleteFormattingAsync(
                            doc, snapshot, required, module, snapshotProgress, cancellationToken);
                        formattingTime = clock.Elapsed - start;
                        return formatted;
                    }
                    var formatting = ReadFormattingAsync();
                    await Task.WhenAll(early, formatting);
                    snapshot = await formatting;
                }
                var first = await early;
                cancellationToken.ThrowIfCancellationRequested();
                progress?.Report(87);
                var last = await ScanBatchAsync(snapshot, deferred, first.Issues.Count,
                    issueProgress, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                var issues = first.Issues;
                issues.AddRange(last.Issues);
                ReduceIssues(issues);
                var failures = first.Failed;
                failures.AddRange(last.Failed);
                failures.Sort(StringComparer.Ordinal);
                var warnings = new List<string>(snapshot.Warnings);
                int suppressed = first.Suppressed + last.Suppressed;
                progress?.Report(95);
                cancellationToken.ThrowIfCancellationRequested();
                bool current = DocumentStateManager.IsSnapshotCurrent(doc, snapshot, out string reason);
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
                if (complete && suppressed == 0)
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
                    ScanDuration = first.Duration + last.Duration, TotalDuration = clock.Elapsed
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

        private sealed class Batch
        {
            public readonly List<IssueItem> Issues = new List<IssueItem>();
            public readonly List<string> Failed = new List<string>();
            public TimeSpan Duration;
            public int Suppressed;
        }

        // No Word objects enter this method. Each batch owns its context and
        // receives the remaining global issue budget from the previous batch.
        private static Task<Batch> ScanBatchAsync(DocumentSnapshot snapshot,
            List<ISpecializedScanner> scanners, int used, IProgress<IReadOnlyList<IssueItem>> progress,
            CancellationToken token)
        {
            if (scanners.Count == 0) return Task.FromResult(new Batch());
            return Task.Run(() =>
            {
                var batch = new Batch();
                var watch = Stopwatch.StartNew();
                using (var context = DocumentScanContext.BeginBatch(snapshot, token, used))
                {
                    var options = new ParallelOptions
                    {
                        CancellationToken = token,
                        MaxDegreeOfParallelism = Math.Max(1, Math.Min(3, Environment.ProcessorCount - 1))
                    };
                    Parallel.ForEach(scanners, options, scanner =>
                    {
                        try
                        {
                            token.ThrowIfCancellationRequested();
                            var items = IssueMetadataService.EnrichAll(scanner.Scan(null));
                            token.ThrowIfCancellationRequested();
                            if (items.Count == 0) return;
                            lock (batch) batch.Issues.AddRange(items);
                            progress?.Report(items);
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex)
                        {
                            lock (batch) batch.Failed.Add(scanner.ModuleType);
                            Debug.WriteLine($"Scanner {scanner.ModuleType}: {ex.Message}");
                        }
                    });
                    batch.Suppressed = context.SuppressedIssueCount;
                }
                batch.Duration = watch.Elapsed;
                return batch;
            }, token);
        }

        private static List<IssueItem> ReduceIssues(List<IssueItem> issues)
        {
            issues.Sort((left, right) =>
            {
                int comparison = left.Start.CompareTo(right.Start);
                if (comparison != 0) return comparison;
                comparison = left.End.CompareTo(right.End);
                if (comparison != 0) return comparison;
                comparison = string.Compare(left.Type, right.Type, StringComparison.Ordinal);
                if (comparison != 0) return comparison;
                return string.Compare(left.RuleId, right.RuleId, StringComparison.Ordinal);
            });

            // Duplicates are rejected by DocumentScanContext before IssueItem
            // allocation, so the bounded list only needs a stable display sort.
            return issues;
        }
    }
}

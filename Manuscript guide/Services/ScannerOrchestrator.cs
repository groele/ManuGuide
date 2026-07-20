using System;
using System.Collections.Generic;
using System.Collections.Concurrent;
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
            PluginSettings settingsSnapshot = SettingsManager.CreateReadSnapshot();
            string settingsHash = DocumentStateManager.ComputeSettingsHash(settingsSnapshot);

            using (SettingsManager.UseReadSnapshot(settingsSnapshot))
            {
                // Build cooperatively on the Word STA thread. Progress<T> keeps UI
                // updates asynchronous and avoids blocking worker threads.
                progress?.Report(5);
                var snapshotWatch = Stopwatch.StartNew();
                var snapshotProgress = new Progress<int>(value =>
                    progress?.Report(5 + value * 30 / 100));
                SnapshotFeatures requiredFeatures = DiagnosticModuleRegistry.GetRequiredSnapshotFeatures(moduleType);
                bool usedSnapshotCache = DocumentStateManager.TryGetReusableSnapshot(
                    doc,
                    requiredFeatures,
                    settingsHash,
                    out DocumentSnapshot snapshot);
                if (!usedSnapshotCache)
                {
                    snapshot = await DocumentSnapshotBuilder.BuildAsync(
                        doc,
                        requiredFeatures,
                        snapshotProgress,
                        cancellationToken);
                    DocumentStateManager.StoreSnapshot(doc, snapshot, settingsHash);
                }
                else
                {
                    progress?.Report(35);
                }
                snapshotWatch.Stop();
                progress?.Report(36);

                if (snapshot.IsComplete && DocumentStateManager.TryGetCachedIssues(
                    doc,
                    moduleType,
                    snapshot,
                    settingsHash,
                    out List<IssueItem> cachedIssues))
                {
                    progress?.Report(100);
                    return new ScanResult
                    {
                        Snapshot = snapshot,
                        Issues = cachedIssues,
                        IsComplete = true,
                        UsedSnapshotCache = true,
                        UsedResultCache = true,
                        SnapshotDuration = snapshotWatch.Elapsed,
                        ScanDuration = TimeSpan.Zero
                    };
                }

                var failedModules = new ConcurrentBag<string>();
                int suppressedIssueCount = 0;
                var scanWatch = Stopwatch.StartNew();
                List<IssueItem> issues = await Task.Run(() =>
                {
                    var allIssues = new List<IssueItem>();

                // Set up the scan context using the snapshot
                using (DocumentScanContext scanContext = DocumentScanContext.Begin(doc, snapshot))
                {
                    progress?.Report(40);

                    // Load matching specialized scanners
                    var scannersToRun = new List<ISpecializedScanner>();
                    if (string.Equals(moduleType, "all", StringComparison.OrdinalIgnoreCase))
                    {
                        foreach (var module in DiagnosticModuleRegistry.FullScanModules)
                        {
                            var scanner = module.CreateScanner();
                            if (scanner != null)
                            {
                                scannersToRun.Add(scanner);
                            }
                        }
                    }
                    else
                    {
                        var scanner = DiagnosticModuleRegistry.CreateScanner(moduleType);
                        if (scanner != null)
                        {
                            scannersToRun.Add(scanner);
                        }
                    }

                    if (scannersToRun.Count == 0)
                    {
                        return allIssues;
                    }

                    // Multi-core parallel scanning enabled by AsyncLocal DocumentScanContext context propagation.
                    int completed = 0;
                    object issuesLock = new object();

                    var parallelOptions = new ParallelOptions
                    {
                        CancellationToken = cancellationToken,
                        MaxDegreeOfParallelism = Math.Max(1, Math.Min(3, Environment.ProcessorCount - 1))
                    };

                    Parallel.ForEach(scannersToRun, parallelOptions, scanner =>
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        try
                        {
                            // doc is passed as null to ensure no accidental COM calls on background thread
                            var scannerIssues = scanner.Scan(null); 
                            if (scannerIssues != null && scannerIssues.Count > 0)
                            {
                                var enriched = IssueMetadataService.EnrichAll(scannerIssues);
                                issueProgress?.Report(enriched);
                                lock (issuesLock)
                                {
                                    allIssues.AddRange(enriched);
                                }
                            }
                        }
                        catch (OperationCanceledException)
                        {
                            throw;
                        }
                            catch (Exception ex)
                            {
                                failedModules.Add(scanner.ModuleType);
                                System.Diagnostics.Debug.WriteLine($"Error scanning with {scanner.ModuleType}: " + ex.Message);
                            }

                        int currentCompleted = System.Threading.Interlocked.Increment(ref completed);
                        int progressValue = 40 + (currentCompleted * 50 / scannersToRun.Count);
                        progress?.Report(progressValue);
                    });
                    suppressedIssueCount = scanContext.SuppressedIssueCount;
                }

                    progress?.Report(94);
                    return ReduceIssues(allIssues);
                }, cancellationToken);

                scanWatch.Stop();
                progress?.Report(100);
                var failures = new List<string>(failedModules);
                failures.Sort(StringComparer.Ordinal);
                var warnings = new List<string>(snapshot.Warnings);
                bool snapshotCurrent = DocumentStateManager.IsSnapshotCurrent(doc, snapshot, out string snapshotReason);
                if (!snapshotCurrent)
                {
                    warnings.Add(snapshotReason + "；本次结果已标记为过期，请重新扫描。");
                    DocumentStateManager.InvalidateDocument(doc);
                }
                bool isComplete = failures.Count == 0 && snapshot.IsComplete && snapshotCurrent;
                if (isComplete && suppressedIssueCount == 0)
                {
                    DocumentStateManager.StoreIssues(doc, moduleType, snapshot, settingsHash, issues);
                }
                return new ScanResult
                {
                    Snapshot = snapshot,
                    Issues = issues,
                    FailedModules = failures,
                    Warnings = warnings,
                    IsComplete = isComplete,
                    UsedSnapshotCache = usedSnapshotCache,
                    WasTruncated = suppressedIssueCount > 0,
                    SuppressedIssueCount = suppressedIssueCount,
                    SnapshotDuration = snapshotWatch.Elapsed,
                    ScanDuration = scanWatch.Elapsed
                };
            }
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

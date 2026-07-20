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
            CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();

            // Build cooperatively on the Word STA thread. Progress<T> keeps UI
            // updates asynchronous and avoids blocking worker threads.
            progress?.Report(5);
            var snapshotWatch = Stopwatch.StartNew();
            var snapshotProgress = new Progress<int>(value =>
                progress?.Report(5 + value * 30 / 100));
            DocumentSnapshot snapshot = await DocumentSnapshotBuilder.BuildAsync(
                doc,
                snapshotProgress,
                cancellationToken);
            snapshotWatch.Stop();
            progress?.Report(36);

            var scanWatch = Stopwatch.StartNew();
            List<IssueItem> issues = await Task.Run(() =>
            {
                var allIssues = new List<IssueItem>();

                // Set up the scan context using the snapshot
                using (DocumentScanContext.Begin(doc, snapshot))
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
                            System.Diagnostics.Debug.WriteLine($"Error scanning with {scanner.ModuleType}: " + ex.Message);
                        }

                        int currentCompleted = System.Threading.Interlocked.Increment(ref completed);
                        int progressValue = 40 + (currentCompleted * 50 / scannersToRun.Count);
                        progress?.Report(progressValue);
                    });
                }

                progress?.Report(94);
                return ReduceIssues(allIssues);
            }, cancellationToken);

            scanWatch.Stop();
            progress?.Report(100);
            return new ScanResult
            {
                Snapshot = snapshot,
                Issues = issues,
                SnapshotDuration = snapshotWatch.Elapsed,
                ScanDuration = scanWatch.Elapsed
            };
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

            var reduced = new List<IssueItem>(issues.Count);
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (IssueItem issue in issues)
            {
                string key = (issue.Type ?? string.Empty) + "|" +
                             (issue.RuleId ?? issue.Subtype ?? string.Empty) + "|" +
                             issue.Start + "|" + issue.End + "|" +
                             (issue.RecommendFix ?? string.Empty);
                if (seen.Add(key))
                {
                    reduced.Add(issue);
                }
            }

            return reduced;
        }
    }
}

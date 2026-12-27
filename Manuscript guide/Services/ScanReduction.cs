using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    // One reducer spans both the text and formatting stages. Each module owns its
    // scanner-order prefix. The global budget selects by (index in prefix, registry
    // order), so neither worker timing nor an already-warm font index wins places.
    internal sealed class ScanReduction
    {
        private sealed class Slot
        {
            internal string Module;
            internal List<IssueItem> Rows;
            internal int Guaranteed;
            internal int Reported;
        }

        private readonly object gate = new object();
        private readonly List<Slot> slots = new List<Slot>();
        private readonly Dictionary<string, Slot> byName = new Dictionary<string, Slot>(StringComparer.Ordinal);
        private readonly IProgress<IReadOnlyList<IssueItem>> progress;
        private readonly CancellationToken token;
        private readonly int capacity;
        private int retained;

        // Older diagnostics inspect these fields on the result of ScanBatchAsync.
        public readonly List<IssueItem> Issues = new List<IssueItem>();
        public readonly List<string> Failed = new List<string>();
        public TimeSpan Duration;
        public int Suppressed;

        internal ScanReduction(IEnumerable<ISpecializedScanner> modules, int used,
            IProgress<IReadOnlyList<IssueItem>> progress, CancellationToken token)
        {
            this.token = token;
            this.progress = progress;
            capacity = DocumentScanContext.MaxIssuesPerScan - Math.Min(DocumentScanContext.MaxIssuesPerScan, Math.Max(0, used));
            foreach (var scanner in modules)
                byName.Add(scanner.ModuleType, new Slot { Module = scanner.ModuleType });
            foreach (var definition in DiagnosticModuleRegistry.AllModules)
                if (byName.TryGetValue(definition.ModuleType, out var slot)) slots.Add(slot);
            // Keep deterministic order for diagnostic/test extensions as well.
            if (slots.Count != byName.Count)
            {
                var extra = new List<Slot>();
                foreach (var slot in byName.Values)
                    if (!slots.Contains(slot)) extra.Add(slot);
                extra.Sort((a, b) => string.CompareOrdinal(a.Module, b.Module));
                slots.AddRange(extra);
            }
            for (int i = 0; i < slots.Count; i++)
                slots[i].Guaranteed = capacity / slots.Count + (i < capacity % slots.Count ? 1 : 0);
        }

        internal Task RunAsync(DocumentSnapshot snapshot, List<ISpecializedScanner> scanners,
            ReviewScope scope, JournalPrecedence priority, bool final, int workers = 0)
        {
            token.ThrowIfCancellationRequested();
            if (scanners.Count == 0 && !final) return Task.CompletedTask;
            return Task.Run(() =>
            {
                var watch = Stopwatch.StartNew();
                var options = new ParallelOptions
                {
                    CancellationToken = token,
                    MaxDegreeOfParallelism = workers > 0 ? workers : Math.Max(1, Math.Min(3, Environment.ProcessorCount - 1))
                };
                Parallel.ForEach(scanners, options, scanner =>
                {
                    token.ThrowIfCancellationRequested();
                    var slot = byName[scanner.ModuleType];
                    List<IssueItem> rows = null;
                    int omitted;
                    using (var context = DocumentScanContext.BeginModule(snapshot, token, capacity, scope, priority))
                    {
                        try
                        {
                            rows = IssueMetadataService.EnrichAll(scanner.Scan(null));
                            token.ThrowIfCancellationRequested();
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex) { Fail(slot, ex); }
                        omitted = context.SuppressedIssueCount;
                    }
                    Submit(slot, rows, omitted);
                });
                token.ThrowIfCancellationRequested();
                if (final) Finish();
                Duration += watch.Elapsed;
            }, token);
        }

        private void Fail(Slot slot, Exception error)
        {
            lock (gate)
                if (!Failed.Contains(slot.Module)) Failed.Add(slot.Module);
            Debug.WriteLine($"Scanner {slot.Module}: {error.Message}");
        }

        private void Submit(Slot slot, List<IssueItem> rows, int omitted)
        {
            List<IssueItem> preview = null;
            lock (gate)
            {
                Suppressed += omitted;
                if (rows == null || rows.Count == 0) return;
                slot.Rows = rows;
                retained += rows.Count;
                if (retained > capacity) Trim();
                // Only publish rows guaranteed to survive even if every unfinished
                // module is dense. These references never enter an executable plan.
                if (progress != null)
                {
                    slot.Reported = Math.Min(slot.Guaranteed, rows.Count);
                    if (slot.Reported > 0) preview = rows.GetRange(0, slot.Reported);
                }
            }
            if (preview != null) Report(slot, preview);
        }

        private void Trim()
        {
            // Find the largest complete round, then distribute the partial round in
            // registry order. Adding another module can only lower a retained prefix,
            // so discarded rows can be released immediately, even across stages.
            int low = 0, high = capacity;
            while (low < high)
            {
                int middle = (low + high + 1) / 2;
                int count = 0;
                foreach (var slot in slots) count += Math.Min(middle, slot.Rows?.Count ?? 0);
                if (count <= capacity) low = middle;
                else high = middle - 1;
            }
            int remaining = capacity;
            foreach (var slot in slots) remaining -= Math.Min(low, slot.Rows?.Count ?? 0);
            foreach (var slot in slots)
            {
                var rows = slot.Rows;
                if (rows == null || rows.Count <= low) continue;
                int keep = low;
                if (remaining > 0) { keep++; remaining--; }
                if (keep < rows.Count) rows.RemoveRange(keep, rows.Count - keep);
            }
            Suppressed += retained - capacity;
            retained = capacity;
        }

        private void Report(Slot slot, List<IssueItem> rows)
        {
            token.ThrowIfCancellationRequested();
            try { progress.Report(rows); }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex) { Fail(slot, ex); }
            token.ThrowIfCancellationRequested();
        }

        private void Finish()
        {
            Issues.Capacity = retained;
            foreach (var slot in slots)
            {
                var rows = slot.Rows;
                if (rows == null) continue;
                if (progress != null && slot.Reported < rows.Count)
                    Report(slot, rows.GetRange(slot.Reported, rows.Count - slot.Reported));
                Issues.AddRange(rows);
                slot.Rows = null;
            }
            Failed.Sort(StringComparer.Ordinal);
            Issues.Sort(Compare);
            token.ThrowIfCancellationRequested();
        }

        private static int Compare(IssueItem left, IssueItem right)
        {
            int result = left.Start.CompareTo(right.Start);
            if (result == 0) result = left.End.CompareTo(right.End);
            if (result == 0) result = string.CompareOrdinal(left.Type, right.Type);
            if (result == 0) result = string.CompareOrdinal(left.RuleId, right.RuleId);
            if (result == 0) result = string.CompareOrdinal(left.Subtype, right.Subtype);
            if (result == 0) result = string.CompareOrdinal(left.RecommendFix, right.RecommendFix);
            return result;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public sealed partial class DocumentScanContext
    {
        internal static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(2);

        private readonly HashSet<IssueReservationKey> reservedIssues = new HashSet<IssueReservationKey>();

        private const int MaxIssuesPerRule = 500;

        private int suppressedIssueCount;

        public static void RecordCandidate(string moduleType, string subtype)
        {
            ScannerRuleStats stats = GetOrCreateStats(moduleType, subtype);
            if (stats != null)
            {
                stats.CandidateCount++;
            }
        }

        public static void RecordIssue(string moduleType, string subtype)
        {
            ScannerRuleStats stats = GetOrCreateStats(moduleType, subtype);
            if (stats != null)
            {
                stats.IssueCount++;
            }
        }

        public static void RecordSkip(string moduleType, string subtype, ScannerSkipReason reason)
        {
            ScannerRuleStats stats = GetOrCreateStats(moduleType, subtype);
            if (stats == null)
            {
                return;
            }

            switch (reason)
            {
                case ScannerSkipReason.ProtectedRange:
                    stats.ProtectedSkipCount++;
                    break;
                case ScannerSkipReason.RangeMismatch:
                    stats.RangeMismatchSkipCount++;
                    break;
                case ScannerSkipReason.AlreadyCorrect:
                    stats.AlreadyCorrectSkipCount++;
                    break;
                case ScannerSkipReason.RuleFilter:
                    stats.RuleFilterSkipCount++;
                    break;
                case ScannerSkipReason.InvalidRange:
                    stats.InvalidRangeSkipCount++;
                    break;
                case ScannerSkipReason.BookmarkFailed:
                    stats.BookmarkFailedSkipCount++;
                    break;
                case ScannerSkipReason.ResultBudget:
                    stats.ResultBudgetSkipCount++;
                    break;
            }
        }

        public static ScannerStatsSnapshot GetStatsSnapshot(string moduleType)
        {
            ScannerStatsSnapshot snapshot = new ScannerStatsSnapshot();
            var ctx = currentLocal.Value;
            if (ctx == null || ctx.RuleStats == null)
            {
                return snapshot;
            }

            lock (ctx.statsLock)
            {
                foreach (ScannerRuleStats stats in ctx.RuleStats.Values)
                {
                    if (!string.IsNullOrEmpty(moduleType) && moduleType != "all" && stats.ModuleType != moduleType)
                    {
                        continue;
                    }

                    snapshot.CandidateCount += stats.CandidateCount;
                    snapshot.IssueCount += stats.IssueCount;
                    snapshot.ProtectedSkipCount += stats.ProtectedSkipCount;
                    snapshot.RangeMismatchSkipCount += stats.RangeMismatchSkipCount;
                    snapshot.AlreadyCorrectSkipCount += stats.AlreadyCorrectSkipCount;
                    snapshot.RuleFilterSkipCount += stats.RuleFilterSkipCount;
                    snapshot.InvalidRangeSkipCount += stats.InvalidRangeSkipCount;
                    snapshot.BookmarkFailedSkipCount += stats.BookmarkFailedSkipCount;
                    snapshot.ResultBudgetSkipCount += stats.ResultBudgetSkipCount;
                }
            }

            return snapshot;
        }

        public static IReadOnlyList<SnapshotTextSpan> GetScannableSpans(string text)
        {
            DocumentScanContext current = currentLocal.Value;
            if (current != null && current.Snapshot != null &&
                current.Snapshot.ScannableRanges != null)
            {
                return current.Snapshot.ScannableRanges;
            }

            if (string.IsNullOrEmpty(text))
            {
                return Array.Empty<SnapshotTextSpan>();
            }

            return new[] { new SnapshotTextSpan { Start = 0, End = text.Length } };
        }

        public static IEnumerable<Match> EnumerateMatches(Regex regex, string text)
        {
            if (regex == null || string.IsNullOrEmpty(text))
            {
                yield break;
            }

            var token = CurrentToken;
            foreach (SnapshotTextSpan span in GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (start >= end) continue;
                // NextMatch keeps the original region and lookbehind boundaries.
                for (Match match = regex.Match(text, start, end - start);
                     match.Success && match.Index < end; match = match.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    yield return match;
                    token.ThrowIfCancellationRequested();
                }
            }
        }

        public static bool TryReserveIssue(
            string moduleType,
            string subtype,
            int start,
            int end,
            string recommendFix,
            out bool budgetExceeded)
        {
            budgetExceeded = false;
            DocumentScanContext context = currentLocal.Value;
            if (context == null)
            {
                return true;
            }

            if (context.reviewScope != null && !IntersectsScope(start, end)) return false;
            string ruleId = context.moduleWorker && context.lastStats != null &&
                context.lastModule == moduleType && context.lastSubtype == subtype
                ? context.lastStats.RuleId : DiagnosticRuleRegistry.ResolveRuleId(moduleType, subtype);
            string ruleKey = string.IsNullOrEmpty(ruleId) ? moduleType + "." + subtype : ruleId;
            // Journal conflicts are neither results nor truncated matches.
            if (context.JournalPriority?.Conflicts(moduleType, subtype, ruleKey, start, end, recommendFix) == true)
            {
                RecordSkip(moduleType, subtype, ScannerSkipReason.RuleFilter);
                return false;
            }
            var reservationKey = new IssueReservationKey(
                moduleType,
                ruleKey,
                start,
                end,
                recommendFix);

            if (context.moduleWorker)
                return context.Reserve(moduleType, ruleKey, reservationKey, out budgetExceeded);
            lock (context.issueBudgetLock)
                return context.Reserve(moduleType, ruleKey, reservationKey, out budgetExceeded);
        }

        private bool Reserve(string moduleType, string ruleKey, IssueReservationKey reservationKey,
            out bool budgetExceeded)
        {
            budgetExceeded = false;
            int moduleCount = 0;
            if (!moduleWorker) issueCountsByModule.TryGetValue(moduleType ?? string.Empty, out moduleCount);
            issueCountsByRule.TryGetValue(ruleKey ?? string.Empty, out int ruleCount);
            int ruleLimit = ruleKey == "ital.variable_italic" ? 300 :
                ruleKey == "ital.existing_italics_review" ? 150 : MaxIssuesPerRule;
            if (acceptedIssueCount >= capacity || moduleCount >= MaxIssuesPerModule || ruleCount >= ruleLimit)
            {
                suppressedIssueCount++;
                budgetExceeded = true;
                return false;
            }
            // Never retain rejected candidates on dense manuscripts.
            if (!reservedIssues.Add(reservationKey)) return false;
            acceptedIssueCount++;
            if (!moduleWorker) issueCountsByModule[moduleType ?? string.Empty] = moduleCount + 1;
            issueCountsByRule[ruleKey ?? string.Empty] = ruleCount + 1;
            return true;
        }

        // Some scanners cap retained positions before a frequency decision.
        // Count the overflow only once those matches qualify as findings.
        internal static void RecordOmittedCandidates(string moduleType, string subtype, int count)
        {
            var context = currentLocal.Value;
            if (count <= 0 || context == null) return;
            lock (context.issueBudgetLock)
            {
                context.suppressedIssueCount += count;
            }

            var stats = GetOrCreateStats(moduleType, subtype);
            if (stats == null) return;
            lock (context.statsLock)
            {
                stats.CandidateCount += count;
                stats.ResultBudgetSkipCount += count;
            }
        }

        public int SuppressedIssueCount
        {
            get
            {
                lock (issueBudgetLock)
                {
                    return suppressedIssueCount;
                }
            }
        }

        private static ScannerRuleStats GetOrCreateStats(string moduleType, string subtype)
        {
            var ctx = currentLocal.Value;
            if (ctx == null || ctx.RuleStats == null)
            {
                return null;
            }

            if (ctx.moduleWorker && ctx.lastStats != null && ctx.lastModule == moduleType && ctx.lastSubtype == subtype)
                return ctx.lastStats;
            string ruleId = DiagnosticRuleRegistry.ResolveRuleId(moduleType, subtype);
            string key = string.IsNullOrEmpty(ruleId) ? moduleType + "." + subtype : ruleId;

            lock (ctx.statsLock)
            {
                if (!ctx.RuleStats.TryGetValue(key, out var stats))
                {
                    ctx.RuleStats[key] = stats = new ScannerRuleStats
                    {
                        ModuleType = moduleType,
                        RuleId = ruleId
                    };
                }

                if (ctx.moduleWorker)
                {
                    ctx.lastModule = moduleType;
                    ctx.lastSubtype = subtype;
                    ctx.lastStats = stats;
                }
                return stats;
            }
        }

        private struct IssueReservationKey : IEquatable<IssueReservationKey>
        {
            private readonly string moduleType;
            private readonly string ruleKey;
            private readonly int start;
            private readonly int end;
            private readonly string recommendFix;

            public IssueReservationKey(string module, string rule, int issueStart, int issueEnd, string fix)
            {
                moduleType = module ?? string.Empty;
                ruleKey = rule ?? string.Empty;
                start = issueStart;
                end = issueEnd;
                recommendFix = fix ?? string.Empty;
            }

            public bool Equals(IssueReservationKey other)
            {
                return start == other.start && end == other.end &&
                       string.Equals(moduleType, other.moduleType, StringComparison.Ordinal) &&
                       string.Equals(ruleKey, other.ruleKey, StringComparison.Ordinal) &&
                       string.Equals(recommendFix, other.recommendFix, StringComparison.Ordinal);
            }

            public override bool Equals(object obj)
            {
                return obj is IssueReservationKey other && Equals(other);
            }

            public override int GetHashCode()
            {
                unchecked
                {
                    int hash = 17;
                    hash = hash * 31 + moduleType.GetHashCode();
                    hash = hash * 31 + ruleKey.GetHashCode();
                    hash = hash * 31 + start;
                    hash = hash * 31 + end;
                    hash = hash * 31 + recommendFix.GetHashCode();
                    return hash;
                }
            }
        }
    }
}

using System;
using System.Linq;
using System.Text;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static int failures;

        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length > 0 && args[0] == TransferExitCommand)
                return RunTransferExitChild(args);
            if (args.Length > 0 && args[0] == "--submission-snapshot-word")
            {
                RunSubmissionSnapshotWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--titles-word")
            {
                RunWordTitleProtectionTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--remediation")
            {
                RunAuditRemediationTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--workspace")
            {
                RunAuditRemediationTests();
                RunKeywordSearchTests();
                RunSelectionTextCleanupTests();
                RunManuscriptPaneTests();
                RunReviewTests();
                RunReviewIndexTests();
                if (args.Contains("--word"))
                {
                    RunWordTermStatisticsTests();
                    RunSelectionTextCleanupWordTests();
                    RunWordReviewTests();
                }
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--word-format-scan")
            {
                RunFormatCancellationTests();
                Run("Word formatted manuscript scan", TestWordFullScan);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--versions")
            {
                RunManuscriptVersionDiffTests();
                RunManuscriptVersionTests();
                RunGitTransportTests();
                RunHistoryIntegrityTests();
                RunComparisonTests();
                RunVersionPackageTests();
                RunVersionDialogTests();
                if (args.Contains("--word")) RunVersionWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--marker-ownership")
            {
                Run("Word mixed fills, manual colors and cross-module ownership", CheckMarkerOwnership);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--architecture")
            {
                RunArchitectureWordTests();
                RunWordWriteGuardWordTests();
                RunWordTitleProtectionTests();
                RunWordContinuousReviewTests();
                RunWordJournalTests();
                RunWordReviewTests();
                return failures == 0 ? 0 : 1;
            }
            // Exercise the complete profile workflow independently of version transport and Word.
            if (args.Length > 0 && args[0] == "--journal-workflow")
            {
                RunJournalFileTests();
                RunJournalRevisionTests();
                RunJournalPreflightTests();
                RunJournalTrialTests();
                RunJournalTrialDialogTests();
                RunPackageRequirementsTests();
                RunConditionalDeclarationTests();
                RunJournalTrialDeltaTests();
                RunSubmissionPlanTests();
                RunJournalSettingsTests();
                RunJournalScriptCompilerTests();
                RunJournalScriptStorageTests();
                RunJournalScriptIntegrationTests();
                RunJournalScriptPaneTests();
                RunSettingsStoreTests();
                RunSettingsRoundTripTests();
                RunPackageAuditTests();
                RunPackageReaderEvidenceTests();
                RunDocxPrivacyTests();
                RunHeaderFooterPrivacyTests();
                RunPackagePrivacyTests();
                RunPackageDialogUsabilityTests();
                RunPackageReferenceCoverageTests();
                RunDocumentEvidenceTests();
                RunPackageTerminologyTests();
                RunSubmissionReadinessTests();
                RunSubmissionIdentityTests();
                RunSubmissionTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--submission")
            {
                RunSubmissionTests();
                if (args.Contains("--word")) RunSubmissionWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--scripts")
            {
                RunJournalScriptCompilerTests();
                RunJournalScriptStorageTests();
                RunJournalScriptIntegrationTests();
                RunJournalScriptPaneTests();
                if (args.Contains("--word")) RunJournalScriptWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--journal")
            {
                RunJournalPaneTests();
                RunWordJournalTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--custom-word")
            {
                RunWordContinuousReviewTests();
                RunWordJournalTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--insights-word")
            {
                RunWordInsightsTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--manuscript-word")
            {
                RunWordSelectionFormattingTests();
                RunWordSamplerTests();
                RunWordPaneTests();
                RunWordCleanupTests();
                RunWordMarkerPerformanceTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--scope-word")
            {
                RunWordScopedReviewTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--review-word")
            {
                RunWordReviewTests();
                RunWordScopedReviewTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--backup")
            {
                RunBackupSafetyTests();
                RunBackupTest("Cloud Word backups export without saving", TestCloudBackup);
                RunBackupTest("Local Word backup preserves original bytes", TestLocalBackup);
                RunBackupTest("Rejected or cancelled backups leave no copies or temporary files", TestRejectedBackups);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--paragraph-word")
            {
                RunParagraphRestoreWordTests();
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--timeline-word")
            {
                RunBackupTest("Word timeline compares pending edits and recovers earlier DOCX with comments", TestWordTimeline);
                RunBackupTest("Two concurrent Word manuscripts with identical names and content keep separate schedules, pins and cleanup", TestWordTwins);
                return failures == 0 ? 0 : 1;
            }
            if (args.Length > 0 && args[0] == "--backup-word")
            {
                RunBackupTest("Word cloud round-trip and 41 native subscript edits", root => WordRoundTrip(root, null));
                if (args.Length > 1)
                    RunBackupTest("Word manuscript round-trip", root => WordRoundTrip(root, args[1]));
                return failures == 0 ? 0 : 1;
            }
            // Long-running desktop validation may be split across clean STA processes.
            // Keep each block identical to the default run so failures can be replayed.
            if (args.Length > 0 && args[0] == "--version-dialog")
            {
                RunVersionDialogTests();
                return failures == 0 ? 0 : 1;
            }
            bool editing = args.Length > 0 && args[0] == "--editing";
            bool workflow = args.Length > 0 && args[0] == "--workflow";
            if (!editing) RunWorkflowRegression();
            if (!workflow) RunEditingRegression(args);
            Console.WriteLine(failures == 0
                ? "PASS: all regression checks completed."
                : "FAIL: " + failures + " regression check(s) failed.");
            return failures == 0 ? 0 : 1;
        }

        private static void RunWorkflowRegression()
        {
            RunReviewTests();
            RunJournalScannerTests();
            RunJournalFileTests();
            RunJournalRevisionTests();
            RunJournalPreflightTests();
            RunJournalTrialTests();
            RunJournalTrialDialogTests();
            RunPackageRequirementsTests();
            RunConditionalDeclarationTests();
            RunJournalTrialDeltaTests();
            RunSubmissionPlanTests();
            RunPackageAuditTests();
            RunPackageReaderEvidenceTests();
            RunDocxPrivacyTests();
            RunHeaderFooterPrivacyTests();
            RunPackagePrivacyTests();
            RunPackageDialogUsabilityTests();
            RunPackageReferenceCoverageTests();
            RunDocumentEvidenceTests();
            RunPackageTerminologyTests();
            RunManuscriptVersionDiffTests();
            RunManuscriptVersionTests();
            RunGitTransportTests();
            RunHistoryIntegrityTests();
            RunComparisonTests();
            RunVersionPackageTests();
            RunVersionDialogTests();
            RunSubmissionReadinessTests();
            RunSubmissionIdentityTests();
            RunPlatformIntegrationTests();
            RunJournalScriptCompilerTests();
            RunJournalScriptStorageTests();
            RunJournalScriptIntegrationTests();
            RunJournalScriptPaneTests();
            RunSubmissionTests();
            RunJournalSettingsTests();
            RunScannerSpeedTests();
            RunContinuousReviewTests();
            RunJournalPaneTests();
            RunReviewIndexTests();
            RunFormattingProbeTests();
            RunFormatCancellationTests();
            RunDefinitionScanTests();
            RunScopedReviewTests();
            RunSelectionBudgetTests();
            RunFormattingProfileTests();
            RunManuscriptPaneTests();
            RunSettingsRoundTripTests();
        }

        private static void RunEditingRegression(string[] args)
        {
            RunSettingsStoreTests();
            RunDeterministicScanTests();
            RunArchitectureTests();
            RunKeywordSearchTests();
            RunSelectionTextCleanupTests();
            RunWordWriteGuardTests();
            RunSelectionFormattingTests();
            RunConsistencyTests();
            RunManuscriptCleanupTests();
            RunCorrectionTests();
            RunScanSafetyTests();
            RunBackupSafetyTests();
            Run("Protected ranges are skipped without copying", TestProtectedRangeEnumeration);
            Run("All-protected documents do not fall back to full text", TestAllProtectedEnumeration);
            Run("Mutation plan is descending and overlap-safe", TestMutationPlan);
            Run("Subscript conversion remains reversible", TestSubscriptConversion);
            Run("Protected range lookup remains logarithmic and correct", TestProtectedRangeLookup);
            Run("Multi-pattern matcher is linear and bounded", TestMultiPatternMatcher);
            Run("Scanner corpus", TestScannerCorpus);
            Run("Rule recommendations remain safe", TestRuleRecommendations);
            Run("Scientific identifiers and abbreviations", TestScientificLabels);
            RunBackupTest("Cloud Word backups export without saving", TestCloudBackup);
            RunBackupTest("Local Word backup preserves original bytes", TestLocalBackup);
            RunBackupTest("Rejected or cancelled backups leave no copies or temporary files", TestRejectedBackups);
            Run("Shared WPF cancellation controls", TestOperationControls);
            Run("Cancellation during regex enumeration", TestCancellation);
            Run("Formatting interval compaction", TestFormattingIndex);
            Run("Disabled rules omit COM indexes", TestFeatureSelection);
            Run("Explicit bounds for italic review and variables", TestItalicLimits);
            Run("Casing limits report minority overflow only", TestCasingLimits);
            Run("Long numeric near miss", TestNumericRun);
            Run("Large-document bounded benchmark", TestLargeDocumentBenchmark);
            if (args.Any(value => string.Equals(value, "--word", StringComparison.OrdinalIgnoreCase)))
            {
                RunWordReviewTests();
                RunWordScopedReviewTests();
                RunWordTermStatisticsTests();
                RunSelectionTextCleanupWordTests();
                RunWordSelectionFormattingTests();
                RunWordSamplerTests();
                RunWordCleanupTests();
                RunWordMarkerPerformanceTests();
                RunWordPaneTests();
                RunWordContinuousReviewTests();
                RunWordJournalTests();
                RunArchitectureWordTests();
                RunWordWriteGuardWordTests();
                RunWordTitleProtectionTests();
                RunJournalScriptWordTests();
                RunSubmissionWordTests();
                RunVersionWordTests();
                RunWordCorrectionTests();
                RunWordScanSafetyTests();
                Run("Word sparse and full format indexes agree", TestSparseFormatting);
                Run("Word formatted manuscript scan", TestWordFullScan);
                Run("Word native-subscript shading cleanup", TestWordShadingCleanup);
                Run("Word native unit exponent formatting", TestWordNativeUnitExponentFormatting);
                Run("Word bookmark batch cleanup remains responsive", TestWordBookmarkBatchCleanup);
            }
        }
    }
}

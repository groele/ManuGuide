using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        public void HandleActiveDocumentChanged(Word.Document doc) => ObserveDocument(doc, false);

        public void HandleDocumentClosing(Word.Document doc)
        {
            if (operations.IsClosed) return;
            ObserveDocument(doc, true);
            HostCleanup.Run(() => DocumentStateManager.InvalidateDocument(doc),
                () => CorrectionTracker.Instance.Clear(doc), ProtectedRangeService.InvalidateCache);
        }

        private void ObserveDocument(Word.Document doc, bool closing)
        {
            if (operations.IsClosed) return;
            var identity = GetDocumentIdentitySafe(doc);
            // Revoke permission during the Word event. Defer only presentation.
            // A queued event cannot clear a newer result or cancel a later job.
            long version = resultVersion;
            bool Retired(string target) => target != null && (string.IsNullOrEmpty(identity) ||
                string.Equals(target, identity, StringComparison.OrdinalIgnoreCase) == closing);
            bool retire = Retired(currentResultDocumentIdentity) ||
                (ActiveOperation?.Kind == OperationKind.Scan && Retired(ActiveOperation.DocumentId));
            operations.DocumentChanged(identity, closing);
            if (Retired(statisticsDocument)) ClearInsights(false);
            if (Retired(figuresDocument)) ClearInsights(true);
            if (Retired(submissionIdentity) || Retired(deferredDocument)) ClearSubmission("文档已切换或关闭，请重新核验。");
            InvalidateFormattingPreview();
            if (!retire || Dispatcher.HasShutdownStarted) return;
            scanComplete = false;
            hasCurrentProtectionSnapshot = false;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                if (operations.IsClosed || version != resultVersion) return;
                ClearCurrentDocumentView(closing ? "文档已关闭，已清除关联结果。" : "已切换文档，请重新检查。");
            }));
        }

        public void Shutdown()
        {
            if (operations.IsClosed) return;
            operations.Shutdown();
            HostCleanup.Run(
                StopAppearanceWatch,
                () => SystemParameters.StaticPropertyChanged -= OnSystemAppearanceChanged,
                () => EventBus.ReviewRequested -= OnReviewRequested,
                () => EventBus.ScanTriggered -= OnScanTriggered,
                () => EventBus.FullScanRequested -= OnFullScanRequested,
                () => EventBus.FullFixRequested -= OnFullFixRequested,
                () => EventBus.ClearHighlightsRequested -= OnClearHighlightsRequested,
                () => EventBus.OpenSettingsRequested -= OnOpenSettingsRequested,
                () => EventBus.SettingsChanged -= OnSettingsChanged,
                () => { if (openModule == null) EventBus.PublishReviewState(new ReviewState()); },
                () => { if (toastTimer != null) { toastTimer.Stop(); toastTimer.Tick -= HideToast; toastTimer = null; } },
                InvalidateFormattingPreview,
                ResetReviewSession);
        }

        internal void OnScanTriggered(string moduleType)
        {
            this.Dispatcher.Invoke(() =>
            {
                this.Visibility = Visibility.Visible;
                if (!operations.CanStartScan || (moduleType == "keyword" && !IsIdle)) return;
                if (ScienceRulesDisabled(moduleType))
                {
                    ShowPanel("science");
                    ShowToast(DiagnosticModuleRegistry.GetDisplayName(moduleType) + "规则已关闭，请先在「管理规则」中启用。");
                    return;
                }
                if (moduleType == "keyword")
                {
                    ShowPanel("keyword");
                    FocusKeywordInput();
                }
                else
                {
                    ShowPanel("active");
                    txtTitleText.Text = DiagnosticModuleRegistry.GetDisplayName(moduleType);

                    // Execute actual scan
                    RunActiveScan(moduleType);
                }
            });
        }

        internal void OnFullScanRequested()
        {
            this.Dispatcher.Invoke(() => RunUiAsync(async () =>
            {
                if (!operations.CanStartScan) return;
                this.Visibility = Visibility.Visible;
                ShowPanel("active");
                txtTitleText.Text = "全文校对";
                await RunFullScanAsync();
            }));
        }

        internal void OnFullFixRequested()
        {
            this.Dispatcher.Invoke(() => RunUiAsync(async () =>
            {
                if (!operations.CanStartScan) return;
                if (ReturnToBatchPreview()) return;
                this.Visibility = Visibility.Visible;
                ShowPanel("active");
                if (selectionSession != null)
                {
                    ShowToast("当前仅校对选区。如需全文修复，请先返回全文。");
                    return;
                }
                txtTitleText.Text = "全文修复";

                if (!await RunScanCoreAsync("all", false, null, refreshMarkers: false) ||
                    !IsIdle || !IsCurrentWindow) return;
                if (CanPreviewBatch) await OpenBatchPreviewAsync();
                else ShowToast(scanTruncated ? "结果已截断，请缩小范围。" : "全文没有符合批量修复条件的建议。");
            }));
        }

        private bool IsSnapshotForDocument(Word.Document doc)
        {
            if (doc == null || currentSnapshotDocument == null || !IsResultForDocument(doc))
            {
                return false;
            }

            if (ReferenceEquals(currentSnapshotDocument, doc))
            {
                return true;
            }

            try
            {
                return string.Equals(
                    currentSnapshotDocument.FullName,
                    doc.FullName,
                    StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private bool IsResultForDocument(Word.Document doc)
        {
            string identity = GetDocumentIdentitySafe(doc);
            return !string.IsNullOrEmpty(currentResultDocumentIdentity) &&
                   AreSameDocument(currentResultDocument, currentResultDocumentIdentity, doc, identity);
        }

        private static bool AreSameDocument(
            Word.Document expectedDocument,
            string expectedIdentity,
            Word.Document candidateDocument,
            string candidateIdentity)
        {
            // A same-path file reopened in another Word instance is a different
            // target. A Save As changes the identity even when the RCW survives.
            return expectedDocument != null && candidateDocument != null &&
                !string.IsNullOrEmpty(expectedIdentity) &&
                string.Equals(expectedIdentity, candidateIdentity, StringComparison.OrdinalIgnoreCase);
        }

        private static string GetDocumentIdentitySafe(Word.Document doc)
        {
            if (doc == null)
            {
                return null;
            }

            try
            {
                return DocumentStateManager.GetDocumentIdentity(doc);
            }
            catch
            {
                return null;
            }
        }

        private void BindResultDocument(Word.Document doc, DocumentSnapshot snapshot)
        {
            ++resultVersion;
            currentResultDocumentIdentity = GetDocumentIdentitySafe(doc);
            currentResultDocument = doc;
            currentResultContentStart = snapshot?.ContentStart ?? 0;
            currentProtectionRanges = new List<ProtectedTextRange>();
            if (snapshot?.ProtectedRanges != null)
            {
                foreach (ProtectedTextRange range in snapshot.ProtectedRanges.Ranges)
                {
                    currentProtectionRanges.Add(new ProtectedTextRange
                    {
                        Start = range.Start,
                        End = range.End,
                        Source = range.Source
                    });
                }
                hasCurrentProtectionSnapshot = true;
            }
            else
            {
                hasCurrentProtectionSnapshot = false;
            }
        }

        private void ResetReviewSession()
        {
            ++resultVersion;
            scanComplete = false;
            scanTruncated = false;
            if (selectionSession != null) currentModuleType = "";
            selectionSession = null;
            currentIssues.Clear();
            reviewIndex = null;
            ignoredSuggestions.Clear();
            persistentIgnoredCount = 0;
            manuscriptIgnoreEntryCount = 0;
            activeIgnoreDocPath = null;
            manuscriptIgnoredRows.Children.Clear();
            panelManuscriptIgnoredDrawer.Visibility = Visibility.Collapsed;
            ResetIssueProgress();
            displayedReview = null;
            batchPicker.Display(null, "");
            lastSingleEdit = null;
            itemsIssueList.ItemsSource = null;
            currentSnapshot = null;
            currentSnapshotDocument = null;
            btnOpenBackup.Visibility = Visibility.Collapsed;
            btnOpenBackup.Tag = null;
            currentResultDocumentIdentity = null;
            currentResultDocument = null;
            currentProtectionRanges.Clear();
            hasCurrentProtectionSnapshot = false;
        }

        private T FindParent<T>(DependencyObject child) where T : DependencyObject
        {
            if (child == null)
            {
                return null;
            }

            DependencyObject parent = VisualTreeHelper.GetParent(child);
            while (parent != null && !(parent is T))
            {
                parent = VisualTreeHelper.GetParent(parent);
            }
            return parent as T;
        }
    }
}

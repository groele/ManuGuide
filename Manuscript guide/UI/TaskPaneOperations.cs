using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;
using Manuscript_guide.Services;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void RunWithWordUiPaused(Action action)
        {
            Word.Application app = WordHost;
            bool originalScreenUpdating = app.ScreenUpdating;

            try
            {
                app.ScreenUpdating = false;
                action();
            }
            finally
            {
                app.ScreenUpdating = originalScreenUpdating;
            }
        }

        private bool TryStartUndoRecord(string name)
        {
            try
            {
                var record = WordHost.UndoRecord;
                if (record.IsRecordingCustomRecord) return false;
                record.StartCustomRecord(name);
                return true;
            }
            catch
            {
                return false;
            }
        }

        private void EndUndoRecord()
        {
            try
            {
                WordHost.UndoRecord.EndCustomRecord();
            }
            catch
            {
            }
        }

        private readonly OperationCoordinator operations = new OperationCoordinator();
        private OperationCoordinator.Lease ActiveOperation => operations.Active;
        private bool IsIdle => !operations.IsClosed && !operations.Busy;

        private async Task<OperationCoordinator.Lease> BeginOperationAsync(Word.Document doc, OperationKind kind)
        {
            var lease = await operations.StartAsync(GetDocumentIdentitySafe(doc), kind);
            try
            {
                EnsureOperationDocumentIsActive(doc, lease.Token);
                operationFooter.Visibility = Visibility.Visible;
                btnOpenBackup.Visibility = Visibility.Collapsed;
                btnOpenBackup.Tag = null;
                btnOpenBackup.ToolTip = null;
                btnCancelOperation.Visibility = Visibility.Visible;
                btnCancelOperation.IsEnabled = true;
                UpdateReviewControls();
                lease.Token.ThrowIfCancellationRequested();
                return lease;
            }
            catch
            {
                EndOperation(lease);
                throw;
            }
        }

        // Read-only tools temporarily borrow the shared progress footer. Do not
        // restore an old backup path after document invalidation or a fresh scan.
        private Action CaptureReviewFooter()
        {
            var review = displayedReview;
            long version = resultVersion;
            string identity = currentResultDocumentIdentity;
            string status = txtFooterStatus.Text;
            var backup = btnOpenBackup.Tag;
            var tip = btnOpenBackup.ToolTip;
            var visibility = btnOpenBackup.Visibility;
            double progress = progressAudit.Value;
            return () =>
            {
                if (!IsIdle || resultVersion != version || !ReferenceEquals(review, displayedReview) ||
                    currentResultDocumentIdentity != identity) return;
                txtFooterStatus.Text = status;
                btnOpenBackup.Tag = backup;
                btnOpenBackup.ToolTip = tip;
                btnOpenBackup.Visibility = visibility;
                progressAudit.Value = progress;
            };
        }

        private void EndOperation(OperationCoordinator.Lease lease)
        {
            if (lease == null || ActiveOperation != lease) return;
            lease.Dispose();
            if (!IsIdle) return;
            btnCancelOperation.Visibility = Visibility.Collapsed;
            operationFooter.Visibility = panelActiveScan.Visibility;
            progressAudit.IsIndeterminate = false;
            UpdateReviewControls();
        }

        private void EnsureOperationDocumentIsActive(Word.Document doc, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string id = GetDocumentIdentitySafe(doc);
            string active = null;
            try { active = GetDocumentIdentitySafe(GetActiveDocument()); }
            catch (System.Runtime.InteropServices.COMException) { }
            if (operations.IsClosed || string.IsNullOrEmpty(id) ||
                (ActiveOperation != null && !string.Equals(ActiveOperation.DocumentId, id, StringComparison.OrdinalIgnoreCase)) ||
                !string.Equals(id, active, StringComparison.OrdinalIgnoreCase))
                throw new OperationCanceledException("活动文档已变化。");
        }

        private static async Task YieldToWordUiAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
            cancellationToken.ThrowIfCancellationRequested();
        }

        private void CancelCurrentOperation_Click(object sender, RoutedEventArgs e)
        {
            if (!operations.Busy || operations.IsClosed) return;
            btnCancelOperation.IsEnabled = false;
            txtFooterStatus.Text = "正在取消当前操作…";
            operations.Cancel(false);
        }

        private System.Windows.Threading.DispatcherTimer toastTimer;
        private System.Windows.Controls.Border activeToast;

        private void ShowToast(string message)
        {
            if (operations.IsClosed) return;
            txtToastMessage.Text = message;
            if (activeToast != null) activeToast.Visibility = Visibility.Collapsed;
            activeToast = lastModule?.IsVisible == true ? lastModule.notice : borderToast;
            activeToast.Visibility = Visibility.Visible;
            if (toastTimer == null)
            {
                toastTimer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(3) };
                toastTimer.Tick += HideToast;
            }
            toastTimer.Stop();
            toastTimer.Start();
        }

        private void HideToast(object sender, EventArgs args)
        {
            toastTimer?.Stop();
            if (activeToast != null) activeToast.Visibility = Visibility.Collapsed;
            activeToast = null;
        }
    }
}

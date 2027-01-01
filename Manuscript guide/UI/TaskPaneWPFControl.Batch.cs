using System.Threading.Tasks;
using System.Windows;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void OpenBatch_Click(object sender, RoutedEventArgs e) => RunUiAsync(OpenBatchPreviewAsync);

        private async Task OpenBatchPreviewAsync()
        {
            if (!IsIdle || !IsCurrentWindow) return;
            if (OfferBatchRefresh)
            {
                await PrepareBatchAsync();
                return;
            }
            if (!CanPreviewBatch || ReturnToBatchPreview()) return;
            ShowPanel("repairs");
            repairScroll.ScrollToTop();
        }

        // Deliberately stop at the new preview. A previous snapshot, ignored
        // item or rule choice is never authorization to write a refreshed row.
        internal async Task PrepareBatchAsync()
        {
            if (!IsIdle || !IsCurrentWindow) return;
            bool refresh = displayedReview != null;
            if (refresh && !NeedsBatchRefresh) return;
            if (refresh && !IsResultForDocument(GetActiveDocument()))
            {
                ShowToast("稿件已切换，请在当前稿件中重新检测。");
                return;
            }
            if (!refresh && selectionSession != null)
            {
                ShowToast(StaleScope);
                return;
            }
            ShowPanel("repairs");
            repairScroll.ScrollToTop();
            bool complete = await RunScanCoreAsync(refresh ? currentModuleType : "all", refresh,
                refresh ? selectionSession : null, refreshMarkers: false);
            if (!complete || !IsCurrentWindow || !IsIdle || !CanPreviewBatch) return;
            RefreshRepairPage();
            repairScroll.ScrollToTop();
        }

        // A ribbon command must not discard a narrower draft, even if another
        // Word pane is active. Only the preview's own button confirms its rows.
        private bool ReturnToBatchPreview()
        {
            if (!IsCurrentWindow || !batchPicker.HasPendingScope(displayedReview, currentSnapshot))
                return false;
            Visibility = Visibility.Visible;
            if (!CanPreviewBatch)
            {
                ShowReviewPanel();
                ShowToast("当前筛选中没有可预览的建议。请调整筛选后核对已保留的选择。");
                return true;
            }
            ShowPanel("repairs");
            batchPicker.RevealPendingScope();
            ShowToast("已保留你的勾选和跳过项。请核对预览后点击「修复所选项」。");
            return true;
        }

        private void ApplyBatchRules_Click(object sender, RoutedEventArgs e) => RunUiAsync(ApplySelectedBatchAsync);

        internal async Task ApplySelectedBatchAsync()
        {
            if (!IsIdle || !CanPreviewBatch || panelRepairs.Visibility != Visibility.Visible) return;
            var plan = displayedReview;
            var approved = batchPicker.Approved(plan, currentSnapshot);
            if (approved.Count == 0) return;
            var preview = batchPicker.Preview;
            ShowReviewPanel();
            if (ReferenceEquals(plan, displayedReview)) await FixCurrentIssuesAsync(false, preview: preview, approved: approved);
        }
    }
}

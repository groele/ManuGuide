using System;
using System.Threading.Tasks;
using System.Windows;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        // Navigation selects a different Word range. Keep a separate snapshot of
        // the user's limits and never read Selection again on a repeat scan.
        private sealed class SelectionSession
        {
            internal string Identity;
            internal BodyCheckpoint Body;
            internal ReviewScope Bounds;
            internal ReviewScope Live;
            internal Word.Range Anchor;
            internal bool ScannedSelection;
            internal bool AnchorMatches(int origin) => Anchor != null &&
                Anchor.Start == origin + Live.Start && Anchor.End == origin + Live.End;
            internal bool Matches(Word.Document doc) =>
                doc != null && !string.IsNullOrEmpty(Identity) &&
                string.Equals(Identity, GetDocumentIdentitySafe(doc), StringComparison.OrdinalIgnoreCase) &&
                Body != null && Body.Matches(doc) && AnchorMatches(doc.Content.Start);
        }

        private SelectionSession selectionSession;
        private ReviewScope ActiveScope => selectionSession?.Bounds;
        private string ReviewTitle => currentModuleType == SelectionCleanupModule ? SelectionCleanupModule : currentModuleType == "all"
            ? (ActiveScope == null ? "全文校对" : "选区校对")
            : currentModuleType == DiagnosticModuleRegistry.Science && ActiveScope != null ? "科学核对 · 选区"
            : DiagnosticModuleRegistry.GetDisplayName(currentModuleType);
        private const string StaleScope = "正文已变化。请重新选择文字，回到首页点击「检查选区」。";

        private SelectionSession CaptureSelection(Word.Document doc)
        {
            if (doc != null)
            {
                var selection = WordHost.Selection;
                var range = selection.Range;
                var body = doc.Content;
                if (selection.Type == Word.WdSelectionType.wdSelectionNormal &&
                    range.StoryType == Word.WdStoryType.wdMainTextStory &&
                    range.Start >= body.Start && range.End <= body.End && range.End > range.Start &&
                    !string.IsNullOrWhiteSpace(range.Text))
                {
                    var limits = new ReviewScope(range.Start - body.Start, range.End - body.Start);
                    return new SelectionSession { Identity = GetDocumentIdentitySafe(doc),
                        Body = new BodyCheckpoint(doc), Bounds = limits, Live = limits, Anchor = range.Duplicate };
                }
            }
            ShowToast("请在 Word 正文中选中要检查的文字。");
            return null;
        }

        private async void SelectionScan_Click(object sender, RoutedEventArgs e) => await RunSelectionScanAsync();

        internal async Task<bool> RunSelectionScanAsync(string module = "all")
        {
            if (!IsIdle) return false;
            try
            {
                var session = CaptureSelection(GetActiveDocument());
                if (session == null) return false;
                ShowPanel("active");
                return await RunScanCoreAsync(module, false, session);
            }
            catch (Exception) { ShowToast("无法读取选区，请重新选择正文。"); return false; }
        }

        private void DocumentOrder_Click(object sender, RoutedEventArgs e)
        {
            if (IsIdle && displayedReview != null) RefreshReview();
        }

        private async void ReviewScope_Click(object sender, RoutedEventArgs e) => await ChangeReviewScopeAsync();

        internal async Task ChangeReviewScopeAsync()
        {
            if (!IsIdle || displayedReview == null) return;
            if (currentModuleType == SelectionCleanupModule)
            {
                ShowToast("整理仅限原选区。要更换范围，请重新选中正文，再整理选区空格。");
                return;
            }
            try
            {
                if (selectionSession == null)
                {
                    var doc = GetActiveDocument();
                    if (!IsResultForDocument(doc) || !(currentSnapshot != null
                            ? DocumentStateManager.IsSnapshotCurrent(doc, currentSnapshot, out _)
                            : lastSingleEdit != null && lastSingleEdit.Matches(doc)))
                    {
                        ShowToast("当前列表已过期，请先重新扫描。");
                        return;
                    }
                    var session = CaptureSelection(doc);
                    if (session == null) return;
                    if (scanTruncated)
                    {
                        await RunScanCoreAsync(currentModuleType, true, session);
                        return;
                    }
                    selectionSession = session;
                }
                else if (selectionSession.ScannedSelection)
                {
                    await RunScanCoreAsync(currentModuleType, true, null);
                    return;
                }
                else selectionSession = null;
                RebuildRuleChoices(true);
                txtTitleText.Text = ReviewTitle;
                RefreshReview();
                txtFooterStatus.Text = ActiveScope == null ? "已返回全文，保留当前筛选。" :
                    "仅显示完整落在原选区内的建议。定位和重扫会保留该范围。";
            }
            catch (Exception) { ShowToast("无法读取选区，请重新选择正文。"); }
        }

        // A batch keeps rows in original coordinates until the next scan.
        // Move only the live end, and only when Word's actual change agrees.
        private void RecordScopeEdit(Word.Document doc, int delta, bool moveRows)
        {
            var session = selectionSession;
            if (session?.Body == null) return;
            int end = session.Live.End + delta;
            if (end <= session.Live.Start || doc.Content.End != session.Body.End + delta)
            {
                session.Body = null;
                return;
            }
            session.Live = new ReviewScope(session.Live.Start, end);
            session.Anchor = doc.Range(currentResultContentStart + session.Live.Start, currentResultContentStart + end);
            if (moveRows) session.Bounds = session.Live;
            session.Body = new BodyCheckpoint(doc);
        }

        private bool ScopeAllowsAction(Word.Document doc, IssueItem item)
        {
            if (selectionSession == null) return true;
            if (ActiveScope.Contains(item) && displayedReview?.Visible.Contains(item) == true &&
                selectionSession.Matches(doc)) return true;
            ShowToast(StaleScope);
            return false;
        }

        private bool InsideLiveScope(Word.Range range)
        {
            var live = selectionSession?.Live;
            return live == null || (range != null && range.StoryType == Word.WdStoryType.wdMainTextStory &&
                range.Start >= currentResultContentStart + live.Start && range.End <= currentResultContentStart + live.End);
        }
    }
}

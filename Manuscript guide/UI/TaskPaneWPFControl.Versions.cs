using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Interop;
using Manuscript_guide.Services;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        internal static bool SavedVersionSource(Word.Document document, string path)
        {
            try
            {
                return document != null && document.Saved && !string.IsNullOrEmpty(document.Path) &&
                    string.Equals(document.FullName, path, StringComparison.OrdinalIgnoreCase);
            }
            catch (System.Runtime.InteropServices.COMException) { return false; }
        }

        internal static bool ChooseManuscriptPair(Window owner, string initialDirectory, out string first, out string second)
        {
            first = second = null;
            var picker = new OpenFileDialog { Title = "第 1 步 · 左侧原稿（只读取已保存的内容）",
                Filter = "Word 文档 (*.docx)|*.docx", Multiselect = false, CheckFileExists = true,
                InitialDirectory = initialDirectory ?? "", RestoreDirectory = true };
            bool Pick() => (owner == null ? picker.ShowDialog() : picker.ShowDialog(owner)) == true;
            if (!Pick()) return false;
            first = picker.FileName;
            picker.FileName = "";
            picker.InitialDirectory = Path.GetDirectoryName(first);
            picker.Title = "第 2 步 · 右侧对照稿（只读取已保存的内容）";
            if (!Pick()) return false;
            second = picker.FileName;
            return true;
        }

        internal static void ComparisonCaptions(string first, string second, out string left, out string right)
        {
            left = ManuscriptVersionDialog.FileIdentity(first);
            right = ManuscriptVersionDialog.FileIdentity(second);
            if (!left.Equals(right, StringComparison.OrdinalIgnoreCase)) return;
            left = Path.GetFullPath(first);
            right = Path.GetFullPath(second);
        }

        private async void CompareFiles_Click(object sender, RoutedEventArgs args)
        {
            if (!IsIdle) return;
            try
            {
                if (!ChooseManuscriptPair(Window.GetWindow(this), null, out string first, out string second) || !IsIdle)
                    return;
                var comparison = await ComparePairAsync(first, second);
                if (comparison == null || !IsIdle || !IsVisible) return;
                ComparisonCaptions(first, second, out var left, out var right);
                var dialog = new ManuscriptComparisonDialog(comparison, left, right);
                if (PresentationSource.FromDependencyObject(this) is HwndSource owner)
                    new WindowInteropHelper(dialog).Owner = owner.Handle;
                dialog.ShowDialog();
            }
            catch (OperationCanceledException) { }
            catch (InvalidOperationException error) { if (!operations.IsClosed) ShowToast(error.Message); }
            catch (Exception)
            {
                if (!operations.IsClosed) ShowToast("无法比较这两份文件，请确认已保存为可在本机读取的 DOCX。");
            }
        }

        // Reading arbitrary disk files must also work when the current document is untitled.
        // Never save Word, borrow the active document's Git history or retain its COM handle.
        internal async Task<ManuscriptComparison> ComparePairAsync(string first, string second)
        {
            if (!IsIdle) return null;
            string identity = host == null && Globals.ThisAddIn == null ? null : GetDocumentIdentitySafe(GetActiveDocument());
            var restore = CaptureReviewFooter();
            var lease = await operations.StartAsync(identity ?? "ManuGuide.DiskPair", OperationKind.CompareFiles);
            try
            {
                operationFooter.Visibility = Visibility.Visible;
                btnOpenBackup.Visibility = Visibility.Collapsed;
                btnCancelOperation.Visibility = Visibility.Visible;
                btnCancelOperation.IsEnabled = true;
                btnCompareFiles.IsEnabled = false;
                progressAudit.IsIndeterminate = true;
                txtFooterStatus.Text = "正在对齐两份稿件的正文…";
                UpdateReviewControls();
                var token = lease.Token;
                var result = await Task.Run(() => ManuscriptVersionStore.CompareFiles(first, second, token), token);
                token.ThrowIfCancellationRequested();
                return lease.CanReport ? result : null;
            }
            finally
            {
                bool restoreFooter = lease.CanReport;
                EndOperation(lease);
                if (!operations.IsClosed)
                {
                    btnCompareFiles.IsEnabled = true;
                    if (restoreFooter) restore();
                }
            }
        }

        internal async Task<bool> RestoreParagraphAsync(Word.Document doc, string path, string candidate,
            Func<ManuscriptParagraphRestore, bool> confirm, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!IsIdle || doc == null || !ReferenceEquals(GetActiveDocument(), doc))
                throw new InvalidOperationException("请重新激活原稿并打开稿件版本。");
            var restoreFooter = CaptureReviewFooter();
            bool writing = false, restored = false;
            var lease = await BeginOperationAsync(doc, OperationKind.Repair);
            try
            {
                using (var linked = CancellationTokenSource.CreateLinkedTokenSource(lease.Token, token))
                {
                    txtFooterStatus.Text = "正在核对 Word 选区…";
                    async Task<bool> Protect(CancellationToken ct)
                    {
                        EnsureOperationDocumentIsActive(doc, ct);
                        txtFooterStatus.Text = "正在创建选区恢复前的备份…";
                        bool created = await CreateOperationPointAsync(doc, BackupOperation.Restore, ct, required: true);
                        EnsureOperationDocumentIsActive(doc, ct);
                        return created;
                    }
                    restored = await ManuscriptParagraphRestore.RestoreAsync(doc, path, candidate, confirm, Protect,
                        linked.Token, () => writing = true);
                    return restored;
                }
            }
            finally
            {
                bool restore = !writing && lease.CanReport;
                EndOperation(lease);
                if (restore) restoreFooter();
                if (writing && !operations.IsClosed)
                {
                    InvalidateFormattingPreview();
                    if (displayedReview != null) ClearCurrentDocumentView(restored ? "选区已恢复，请重新扫描稿件。" :
                        "未能确认选区恢复结果，请核对原文并重新扫描稿件。", false);
                }
            }
        }

        private void ManuscriptVersions_Click(object sender, RoutedEventArgs args)
        {
            if (!IsIdle) return;
            try
            {
                string path;
                Word.Document original = null;
                bool lookup = sender == btnVersionLookup;
                if (lookup)
                {
                    var picker = new OpenFileDialog { Title = "选取或输入原来的 DOCX 路径，可查找已移动或丢失的稿件",
                        Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx",
                        CheckFileExists = false, CheckPathExists = false, Multiselect = false, AddExtension = true };
                    if (picker.ShowDialog() != true || !IsIdle) return;
                    path = picker.FileName;
                }
                else
                {
                    original = GetActiveDocument();
                    if (original == null || string.IsNullOrEmpty(original.Path))
                    { ShowToast("请先在 Word 中将稿件保存为本机 DOCX。"); return; }
                    path = original.FullName;
                }
                var store = new ManuscriptVersionStore(path);
                bool Ready() => IsIdle && SavedVersionSource(GetActiveDocument(), path);
                async Task<bool> BeforeRestore(System.Threading.CancellationToken token)
                {
                    if (lookup) return false;
                    var current = GetActiveDocument();
                    if (!IsIdle || current == null || current.FullName != path)
                        throw new InvalidOperationException("当前稿件已切换，请重新打开稿件版本。");
                    var lease = await BeginOperationAsync(current, OperationKind.Backup);
                    try
                    {
                        using (var linked = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(lease.Token, token))
                            return await CreateOperationPointAsync(current, BackupOperation.Restore, linked.Token);
                    }
                    finally { EndOperation(lease); }
                }
                // Looking up lost files and comparing arbitrary disk manuscripts are read-only.
                RestoreParagraphAction restore = null;
                if (!lookup)
                    restore = (owner, source, text, token) => RestoreParagraphAsync(original, path, text,
                        preview => new ManuscriptParagraphPreview(source, preview) { Owner = owner }.ShowDialog() == true, token);
                new ManuscriptVersionDialog(path, Ready, store, BeforeRestore, restore).ShowFor(this);
            }
            catch (InvalidOperationException e) { ShowToast(e.Message); }
            catch (Exception) { ShowToast("无法打开稿件版本，请检查本机文件路径和权限。"); }
        }
    }
}

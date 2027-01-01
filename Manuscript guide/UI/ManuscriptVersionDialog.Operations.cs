using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    internal sealed partial class ManuscriptVersionDialog
    {
        private Task SearchAsync()
        {
            if (active != null) return Task.CompletedTask;
            string text = query.Text.Trim();
            if (text.Length == 0) return ClearSearchAsync();
            var selected = Selected;
            var pinned = Target;
            return RunAsync("正在搜索全部本机版本…", token => store.SearchHistory(text, token), found =>
            {
                if (matches == null)
                {
                    returnId = selected?.Id;
                    returnOffset = offset;
                }
                bool sameQuery = appliedQuery == text;
                appliedQuery = text;
                matches = found;
                int start = sameQuery && offset < found.Count ? offset : 0;
                ShowMatches(start, selected?.Id, pinned);
            });
        }

        private void ShowMatches(int start, string selected, ManuscriptVersion pinned)
        {
            SetHistory(matches.Skip(start).Take(PageSize + 1).ToArray(), selected, start, pinned);
            Tell(matches.Count == 0 ? "没有匹配项。按 Ctrl+F 修改搜索条件，或清除搜索。" :
                $"全部本机历史中找到 {matches.Count} 个节点。清除搜索可回到原位置。");
        }

        private Task PageAsync(int start)
        {
            if (active != null || PendingQuery) return Task.CompletedTask;
            if (matches == null) return RefreshAsync(start);
            if (start >= 0 && start < matches.Count) ShowMatches(start, null, Target);
            return Task.CompletedTask;
        }

        private void ResetSearch()
        {
            matches = null;
            query.Text = appliedQuery = "";
            returnOffset = 0;
            returnId = null;
        }

        private Task ClearSearchAsync()
        {
            if (active != null) return Task.CompletedTask;
            if (matches != null) return RefreshAsync(returnOffset, restoreSelection: returnId, endSearch: true);
            query.Clear();
            query.Focus();
            return Task.CompletedTask;
        }

        internal Task RefreshAfterSyncAsync(string received)
        {
            ShowMode();
            return received == null ? RefreshCurrentAsync() : RefreshAsync(received: received, endSearch: true);
        }

        private bool ConfirmSaved()
        {
            try { if (savedAndActive()) return true; }
            catch (Exception) { }
            Tell("请关闭此窗口，在 Word 中打开并保存相同路径的原稿后再试。", true);
            return false;
        }

        private async Task CommitAsync()
        {
            string note = message.Text.Trim();
            if (active != null || note.Length == 0 || !ConfirmSaved()) return;
            ManuscriptVersion saved = null;
            bool reload = offset != 0 || matches != null;
            await RunAsync("正在保存完整稿件…", token => store.Commit(note, token), version =>
            {
                message.Clear();
                saved = version;
                if (reload) return;
                ResetSearch();
                SetHistory(new[] { version }.Concat(entries.Where(v => v.Id != version.Id)).ToArray(),
                    version.Id, 0, Target, more: hasMore);
            }, writes: true);
            if (saved == null) return;
            if (reload) await RefreshAsync(restoreSelection: saved.Id, endSearch: true);
            bool visible = Selected?.Id == saved.Id;
            Tell($"已保存节点 {Short(saved)}。" + (visible ? "原稿保持不变。" : "请清除搜索并刷新列表。"), !visible);
        }

        private static string ShortCaption(ManuscriptVersion version)
        {
            if (version == null) return "当前已保存稿";
            string text = version.Message;
            if (text.Length > 28) text = text.Substring(0, char.IsHighSurrogate(text[27]) ? 27 : 28) + "…";
            return Short(version) + "  " + text;
        }

        private async Task CompareAsync()
        {
            var before = Selected;
            var after = Target;
            if (active != null || before == null || before.Id == after?.Id || (after == null && !ConfirmSaved())) return;
            ManuscriptComparison diff = null;
            await RunAsync("正在比较正文…", token => store.CompareDetailed(before.Id, after?.Id, token), result =>
            {
                if (after == null && !ConfirmSaved()) { preview.Text = "稿件状态已变化，请保存后重新比较。"; return; }
                preview.Text = result.Summary;
                preview.ScrollToHome();
                status.Text = $"从 {Short(before)} 到 {(after == null ? "当前已保存稿" : Short(after))}。仅比较可读取的正文。";
                diff = result;
            }, comparing: true);
            Present(diff, ShortCaption(before), ShortCaption(after), restoreParagraph);
        }

        private async Task ChooseFilesAsync()
        {
            if (active != null) return;
            string first, second;
            try
            {
                if (!TaskPaneWPFControl.ChooseManuscriptPair(window, Path.GetDirectoryName(path), out first, out second)) return;
            }
            catch (Exception) { status.Text = "未能打开文件选择器，请检查路径后重试。"; return; }
            await CompareSavedFilesAsync(first, second);
        }

        internal async Task CompareSavedFilesAsync(string first, string second)
        {
            if (active != null) return;
            ManuscriptComparison comparison = null;
            TaskPaneWPFControl.ComparisonCaptions(first, second, out var left, out var right);
            await RunAsync("正在读取两份已保存的稿件…", token => ManuscriptVersionStore.CompareFiles(first, second, token), value =>
            {
                comparison = value;
                preview.Text = left + "  →  " + right + "\r\n" + value.Summary;
                preview.ScrollToHome();
                status.Text = "已比较两份磁盘稿。未包含 Word 中尚未保存的编辑。";
            }, comparing: true);
            Present(comparison, left, right);
        }

        private Task RestoreAsync(bool withHistory)
        {
            var selected = Selected;
            if (active != null || selected == null) return Task.CompletedTask;
            try
            {
                string stem = Path.GetFileNameWithoutExtension(path);
                string action = withHistory ? "另存并接续本机历史" : "仅存副本，不附带历史";
                var dialog = new SaveFileDialog { Title = action + " · " + Title(selected), InitialDirectory = Path.GetDirectoryName(path),
                    Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx", AddExtension = true, OverwritePrompt = false,
                    FileName = $"{(stem.Length <= 80 ? stem : "稿件")}-{(withHistory ? "接续" : "副本")}-{Short(selected)}.docx" };
                if (dialog.ShowDialog(window) != true) return Task.CompletedTask;
                return SaveSelectedAsync(selected.Id, dialog.FileName, withHistory);
            }
            catch (Exception) { status.Text = "无法选择副本位置，请检查文件名和目录。"; return Task.CompletedTask; }
        }

        internal Task SaveSelectedAsync(string expectedId, string destination, bool withHistory)
        {
            var selected = Selected;
            if (active != null || selected == null || selected.Id != expectedId) return Task.CompletedTask;
            if (File.Exists(destination) || string.Equals(path, destination, StringComparison.OrdinalIgnoreCase))
            {
                Tell("无法覆盖原稿或已有文件。请换一个文件名。", true);
                return Task.CompletedTask;
            }
            bool protectedOriginal = false;
            return RunAsync(withHistory ? "正在另存稿件并接续本机历史…" : "正在另存副本…", token =>
            {
                if (withHistory) store.ContinueAt(selected.Id, destination, token);
                else store.Restore(selected.Id, destination, token);
                return destination;
            }, file =>
            {
                status.Text = withHistory ? $"已接续至 {Short(selected)}。请在 Word 中打开新稿，云端同步需另行设置。" :
                    $"已另存 {Short(selected)} 的副本，未附带历史。原稿保持不变。";
                if (protectedOriginal) status.Text += " 已建立恢复前副本。";
                status.ToolTip = WrappedTip(file);
                preview.Text = (withHistory ? "新稿位置" : "副本位置") + "\r\n" + file;
                preview.ScrollToHome();
            }, writes: true, prepare: async token =>
            {
                if (beforeRestore != null) protectedOriginal = await beforeRestore(token);
            });
        }

        private async Task RunAsync<T>(string progress, Func<CancellationToken, T> operation, Action<T> success,
            bool writes = false, bool comparing = false, Func<CancellationToken, Task> prepare = null)
        {
            if (active != null) return;
            using (var source = new CancellationTokenSource())
            {
                active = source;
                Tell(progress);
                if (comparing) preview.Text = progress;
                void Failure(string text)
                {
                    Tell(text, true);
                    if (comparing) preview.Text = "本次未生成比较结果。请检查所选稿件和节点后重试。";
                }
                UpdateActions();
                try
                {
                    if (prepare != null) await prepare(source.Token);
                    var value = await Task.Run(() => operation(source.Token), source.Token);
                    // Respect a late cancellation except when a write has already succeeded.
                    if (!writes) source.Token.ThrowIfCancellationRequested();
                    success(value);
                }
                catch (OperationCanceledException) { Failure("已取消。"); }
                catch (InvalidOperationException ex) { Failure(ex.Message); }
                catch (Exception) { Failure("操作未完成。请检查本机 Git、文档和目录权限后重试。"); }
                finally { active = null; UpdateActions(); }
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed partial class PackageAuditDialog
    {
        internal void ShowResult(PackageResult value)
        {
            reviewedFiles = null;
            report = value;
            ordered = report.OrderedFindings;
            scope.Text = string.IsNullOrWhiteSpace(report.EvidenceSummary) ? Scope : report.EvidenceSummary;
            localHints.IsExpanded = false;
            Display();
            UpdateActions();
        }

        private void ClearResults(bool keepFilters = false)
        {
            reviewedFiles = null;
            report = null;
            ordered = Array.Empty<PackageFinding>();
            scope.Text = Scope;
            findings.Clear();
            ShowLocalHints("", 0);
            if (keepFilters) return;
            pending.IsChecked = false;
            filter.Clear();
        }

        private void ShowLocalHints(string text, int count)
        {
            localText.Text = text;
            localScroll.ScrollToHome();
            localHints.Header = count == 0 ? "" : $"本机提示 · {count} 项（不随结果复制或导出）";
            if (count == 0) localHints.IsExpanded = false;
            localHints.Visibility = count == 0 ? Visibility.Collapsed : Visibility.Visible;
        }

        private void Display()
        {
            if (report == null) return;
            string query = filter.Text.Trim();
            var shared = new StringBuilder();
            var hints = new StringBuilder();
            int number = 0, count = 0, shown = 0;
            foreach (var row in ordered)
            {
                // Assign before filtering so the same row keeps its reference in both views.
                ++number;
                if (pending.IsChecked == true && row.Level == "Info") continue;
                if (query.Length > 0 && !Matches(row.Title, query) && !Matches(row.Detail, query) && !Matches(row.LocalHint, query))
                    continue;
                ++shown;
                if (shared.Length != 0) shared.AppendLine().AppendLine();
                shared.Append(number).Append("  【").Append(row.Label).Append("】").AppendLine(row.Title).Append(row.Detail);
                if (string.IsNullOrEmpty(row.LocalHint)) continue;
                if (count++ > 0) hints.AppendLine();
                hints.Append(number).Append("  ").Append(row.Title).Append("　").Append(row.LocalHint);
            }
            summary.Text = report.Summary + (shown == ordered.Length ? "" : $"  ·  显示 {shown}/{ordered.Length}");
            ShowLocalHints(hints.ToString(), count);
            string text = shared.ToString();
            findings.Text = text.Length != 0 ? text : query.Length == 0 ?
                "本次核对范围内没有待办项。" : "没有符合筛选条件的项目。请清除筛选或取消“只看待办”。";
            findings.ScrollToHome();
        }

        private static bool Matches(string text, string query) =>
            !string.IsNullOrEmpty(text) && text.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;

        private void CancelRun()
        {
            if (active == null || active.IsCancellationRequested) return;
            summary.Text = "正在取消核对…";
            active.Cancel();
            UpdateActions();
        }

        private static bool VerifyFiles(PackageReader.FileStamp[] stamps, CancellationToken token)
        {
            foreach (var stamp in stamps)
            {
                token.ThrowIfCancellationRequested();
                if (stamp == null || !stamp.StillCurrent(token)) return false;
            }
            return stamps.All(stamp => stamp.MetadataCurrent(token));
        }

        private static string ChangedFiles(PackageInput[] inputs,
            PackageReader.FileStamp[] before, PackageReader.FileStamp[] after)
        {
            if (before == null || before.Length != inputs.Length) return "";
            var changed = new List<string>();
            for (int i = 0; i < inputs.Length; ++i)
            {
                // Two failed reads give no evidence of a change, or of a match.
                if (before[i] == null ? after[i] == null : before[i].SameVersion(after[i])) continue;
                changed.Add(PackageAudit.RoleName(inputs[i].Role) + " #" + (i + 1));
            }
            if (changed.Count == 0) return "";
            string names = string.Join("、", changed.Take(2));
            return names + (changed.Count > 2 ? " 等 " + changed.Count + " 份" : "");
        }

        internal async Task AuditAsync(string destination, bool pendingOnly = false)
        {
            if (active != null || !files.Any(f => f.Role == PackageRole.Main) ||
                (destination != null && report == null)) return;
            var previous = report;
            var snapshot = files.ToArray();
            SettingsStore target = null;
            if (destination != null)
            {
                try
                {
                    destination = Path.GetFullPath(destination);
                    if (!Path.GetExtension(destination).Equals(".html", StringComparison.OrdinalIgnoreCase) ||
                        snapshot.Any(i => i.Path.Equals(destination, StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidDataException();
                    target = SettingsStore.CaptureExport(destination);
                }
                catch (Exception error) when (!(error is OutOfMemoryException))
                {
                    summary.Text = "无法确认导出位置，请另存为新的 HTML 清单。";
                    return;
                }
            }
            bool checkTerms = useTerms.IsChecked == true, checkFiles = useFiles.IsChecked == true;
            bool checkMain = useMain.IsChecked == true;
            var privacyScope = (PackagePrivacyScope)privacy.SelectedIndex;
            int options = (checkTerms ? 1 : 0) | (checkFiles ? 2 : 0) | (checkMain ? 4 : 0) |
                ((int)privacyScope << 3);
            var before = options == reviewedOptions ? reviewedFiles : null;
            var profile = checkTerms || checkFiles || checkMain ? journal : null;
            bool verify = destination != null && before?.Length == snapshot.Length &&
                previous?.ReadCount == snapshot.Length;
            using (var pendingRun = new CancellationTokenSource())
            {
                active = pendingRun;
                ClearResults(keepFilters: destination != null);
                summary.Text = verify ? "正在逐份复核导出前的文件内容…" : "正在读取已保存的文件并核对各项要求…";
                UpdateActions();
                try
                {
                    // Show the busy state and service a queued cancellation before starting file I/O.
                    await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
                    pendingRun.Token.ThrowIfCancellationRequested();
                    var token = pendingRun.Token;
                    bool reused = verify && await Task.Run(() => VerifyFiles(before, token), token);
                    token.ThrowIfCancellationRequested();
                    var stamps = reused ? before : new PackageReader.FileStamp[snapshot.Length];
                    var current = reused ? previous : await Task.Run(() => PackageAudit.RunSelected(snapshot, profile,
                        acronymExceptions, checkTerms, checkFiles, token, checkMain, stamps, privacyScope), token);
                    token.ThrowIfCancellationRequested();
                    string changed = reused ? "" : ChangedFiles(snapshot, before, stamps);
                    ShowResult(current);
                    reviewedFiles = stamps;
                    reviewedOptions = options;
                    if (changed.Length != 0)
                    {
                        scope.Text = changed + " 有变化　待确认 " + previous.ReviewCount + " → " + current.ReviewCount +
                            "　未核验 " + previous.UnknownCount + " → " + current.UnknownCount;
                    }
                    if (destination == null) return;
                    // Do not silently export a different revision even if its findings
                    // are identical. Unreadable inputs are fully rechecked every time.
                    if (!reused && (verify || changed.Length != 0 || before == null ||
                        previous.EvidenceSummary != current.EvidenceSummary || previous.ToText() != current.ToText() ||
                        !previous.Findings.Select(r => r.LocalHint).SequenceEqual(current.Findings.Select(r => r.LocalHint))))
                    {
                        pending.IsChecked = false;
                        filter.Clear();
                        Display();
                        summary.Text = "清单已更新，请复核后再导出。";
                        return;
                    }
                    pendingRun.Token.ThrowIfCancellationRequested();
                    string html = pendingOnly ? current.ToPendingHtml() : current.ToHtml();
                    try { target.WriteCheckedExport(new UTF8Encoding(false, true).GetBytes(html)); }
                    catch (IOException)
                    {
                        summary.Text = "目标清单已变化或无法写入，请另存为新文件。";
                        return;
                    }
                    summary.Text = (pendingOnly ? "已导出待办清单。 " : "已导出全部项目。 ") + report.Summary;
                }
                catch (OperationCanceledException) { summary.Text = "核对已取消。"; }
                catch (Exception) { summary.Text = "读取或导出失败，请确认文件可用并重试。"; }
                finally { if (report == null) ClearResults(); active = null; UpdateActions(); }
            }
        }
    }
}

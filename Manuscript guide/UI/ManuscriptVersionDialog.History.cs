using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed partial class ManuscriptVersionDialog
    {
        private void ShowMode()
        {
            string mode = store.ModeLabel;
            cloud.Content = mode + " ▾";
            AutomationProperties.SetName(cloud, "同步设置，当前为" + mode);
        }

        private void Tell(string text, bool warning = false)
        {
            status.SetResourceReference(TextBlock.ForegroundProperty, warning ? "PaneWarning" : "PaneSecondary");
            status.FontWeight = warning ? FontWeights.SemiBold : FontWeights.Normal;
            status.Text = text;
            status.ToolTip = null;
        }

        private void UpdateActions()
        {
            bool idle = active == null;
            bool current = idle && !PendingQuery;
            bool chosen = current && history.SelectedIndex >= 0;
            message.IsEnabled = query.IsEnabled = refresh.IsEnabled = cloud.IsEnabled = files.IsEnabled = idle;
            find.IsEnabled = idle && (query.Text.Trim().Length > 0 || matches != null);
            clear.IsEnabled = idle && (query.Text.Length > 0 || matches != null);
            newer.IsEnabled = current && offset > 0;
            older.IsEnabled = current && hasMore;
            commit.IsEnabled = idle && !string.IsNullOrWhiteSpace(message.Text);
            history.IsEnabled = current && entries.Count != 0;
            target.IsEnabled = restore.IsEnabled = resume.IsEnabled = chosen;
            compare.IsEnabled = chosen && target.SelectedIndex >= 0 && Selected.Id != Target?.Id;
            close.Content = idle ? "关闭" : "取消";
            AutomationProperties.SetName(close, (string)close.Content);
        }

        private void SelectionChanged()
        {
            if (binding) return;
            if (active == null) Tell("仅存副本只保留文件。要在新稿继续记录历史，请选“另存并接续”。");
            UpdateActions();
            if (Selected == null)
                preview.Text = matches != null ? "未找到匹配节点。可试用部分说明、ID 前缀或日期，例如 2026-12-27。\r\n清除搜索可返回之前选中的节点。" :
                    "输入说明并保存第一个节点，或在同步设置中接收历史。\r\n还没有节点时，也可以直接比较两份已保存的 DOCX 文件。";
            else
            {
                string source = "所选节点  " + Title(Selected);
                preview.Text = source + "\r\n" + (Target?.Id == Selected.Id ?
                    "两边选择了同一个节点。请换一个对照版本。" :
                    "对照版本  " + (Target == null ? "当前已保存稿" : Title(Target)) +
                    "\r\n\r\n点击“并排比较”查看正文差异。另存时始终使用上方所选节点。");
            }
            preview.ScrollToHome();
        }

        private static string LocalTime(ManuscriptVersion version) =>
            version.Created.ToLocalTime().ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);

        private static string Title(ManuscriptVersion version) =>
            $"{LocalTime(version)}    {Short(version)}    {version.Message}";

        private static ListBoxItem VersionItem(ManuscriptVersion version)
        {
            var row = new DockPanel();
            var id = new TextBlock { Text = Short(version), FontFamily = new FontFamily("Consolas"), FontSize = 12,
                Width = 62, TextAlignment = TextAlignment.Right, VerticalAlignment = VerticalAlignment.Center };
            var date = new TextBlock { Text = LocalTime(version), FontSize = 12, Margin = new Thickness(8,0,8,0),
                VerticalAlignment = VerticalAlignment.Center };
            if (!SystemParameters.HighContrast)
            {
                id.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                date.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            }
            Right(row, id);
            Right(row, date);
            row.Children.Add(new TextBlock { Text = version.Message, TextTrimming = TextTrimming.CharacterEllipsis,
                FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center });
            var item = new ListBoxItem { Content = row, Tag = version,
                ToolTip = new TextBlock { MaxWidth = 400, TextWrapping = TextWrapping.Wrap,
                    Text = version.Message + "\n" + LocalTime(version) + "\n" + version.Id },
                HorizontalContentAlignment = HorizontalAlignment.Stretch };
            AutomationProperties.SetName(item, Title(version));
            return item;
        }

        private void AddTarget(ManuscriptVersion version)
        {
            target.Items.Add(new ComboBoxItem { Content = Short(version) + "    " + version.Message, ToolTip = Title(version),
                Tag = version, MaxWidth = 620 });
        }

        private void SetHistory(IReadOnlyList<ManuscriptVersion> versions, string select, int start,
            ManuscriptVersion pinned = null, bool more = false)
        {
            binding = true;
            try
            {
                history.Items.Clear();
                target.Items.Clear();
                offset = start;
                hasMore = more || versions.Count > PageSize;
                pages.Visibility = hasMore || offset != 0 ? Visibility.Visible : Visibility.Collapsed;
                entries = versions.Take(PageSize).ToArray();
                target.Items.Add("当前已保存稿");
                int index = entries.Count > 0 ? 0 : -1;
                int targetIndex = 0;
                for (int i = 0; i < entries.Count; i++)
                {
                    var version = entries[i];
                    history.Items.Add(VersionItem(version));
                    AddTarget(version);
                    if (version.Id == pinned?.Id) targetIndex = i + 1;
                    if (version.Id == select) index = i;
                }
                if (targetIndex == 0 && pinned != null)
                {
                    targetIndex = target.Items.Count;
                    AddTarget(pinned);
                }
                count.Text = offset != 0 || hasMore ? $"{offset + 1}–{offset + entries.Count}" : $"{entries.Count} 个";
                if (matches != null)
                {
                    count.Text = hasMore || offset > 0 ? count.Text + "/" + matches.Count : $"匹配 {matches.Count} 个";
                    count.SetResourceReference(TextBlock.ForegroundProperty, SystemParameters.HighContrast ? "PaneText" : "PaneAccent");
                }
                else count.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                count.ToolTip = count.Text;
                empty.Text = matches != null ? "没有符合条件的节点" : "还没有保存节点";
                empty.Visibility = entries.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                history.SelectedIndex = index;
                if (index >= 0) history.ScrollIntoView(history.SelectedItem);
                target.SelectedIndex = targetIndex;
            }
            finally { binding = false; }
            SelectionChanged();
        }

        private Task RefreshCurrentAsync() => matches != null || PendingQuery ?
            SearchAsync() : RefreshAsync(offset);

        private Task RefreshAsync(int start = 0, string received = null, string restoreSelection = null, bool endSearch = false)
        {
            string selected = received ?? restoreSelection ?? Selected?.Id;
            var pinned = Target;
            return RunAsync("正在读取本机版本…", token => store.History(start, token), versions =>
            {
                if (start != 0 && versions.Count == 0) { Tell("历史已变化，请刷新后再试。", true); return; }
                if (endSearch) ResetSearch();
                SetHistory(versions, selected, start, pinned);
                if (received != null)
                {
                    if (Selected?.Id != received)
                    {
                        history.SelectedIndex = -1;
                        Tell("已接收历史，当前 Word 稿件未更新。新节点不在本页，请翻页核对。", true);
                        return;
                    }
                    Tell($"已选中接收节点 {Short(Selected)}。当前 Word 稿件未更新。", true);
                    preview.Text = "如需在这台电脑继续写作，请点“另存并接续”，再用 Word 打开新稿。新稿保留截至此节点的本机历史，云端同步需另行设置。";
                    return;
                }
                status.Text = entries.Count == 0 ? "本机需有 Git。在 Word 中保存文档后，输入说明即可保存节点。" :
                    "已载入版本。选择节点后可比较正文或另存副本。";
            });
        }

        private void Present(ManuscriptComparison diff, string left, string right, RestoreParagraphAction restore = null)
        {
            if (diff == null || window?.IsVisible != true) return;
            try
            {
                new ManuscriptComparisonDialog(diff, left, right, restore) { Owner = window }.ShowDialog();
            }
            catch (Exception) { status.Text = "无法展开并排对照，仍可在下方查看本次比较摘要。"; }
        }
    }
}

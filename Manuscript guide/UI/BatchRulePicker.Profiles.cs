using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class BatchRulePicker
    {
        private void Report(string message, bool warning = false)
        {
            profileStatus.Text = message;
            profileStatus.SetResourceReference(TextBlock.ForegroundProperty, warning ? "PaneWarning" : "PaneSecondary");
            unmatched.IsExpanded = false;
            unmatched.Visibility = Visibility.Collapsed;
            unmatchedDetails.Text = "";
        }

        private void WithStorage(Action action)
        {
            try { action(); }
            catch (InvalidOperationException error) { Report(error.Message, true); }
            catch (Exception error) when (error is InvalidDataException || error is System.Xml.XmlException ||
                error is UnauthorizedAccessException || error is IOException || error is System.Security.SecurityException ||
                error is ArgumentException)
            {
                Report("无法读写常用方案。请检查本机文件后，折叠并重新展开常用方案。", true);
            }
        }

        private void LoadProfiles(string revision)
        {
            var items = store.Read();
            profileList.ItemsSource = items;
            profileList.SelectedItem = items.FirstOrDefault(p => p.Revision == revision) ?? items.FirstOrDefault();
            if (items.Count == 0) Report("先勾选规则，再保存为方案。方案仅保存在本机。");
            UpdateSelection();
        }

        private void Profiles_Expanded(object sender, RoutedEventArgs e)
        {
            if (e.OriginalSource != profiles) return;
            string revision = Current?.Revision;
            profileList.ItemsSource = null;
            WithStorage(() => LoadProfiles(revision));
        }

        private void Profiles_Collapsed(object sender, RoutedEventArgs e)
        {
            if (e.OriginalSource == profiles && Editing) EndEdit();
        }

        private void ProfileList_Changed(object sender, SelectionChangedEventArgs e)
        {
            profiles.Header = "常用方案";
            if (Current != null)
            {
                profileList.ToolTip = Current.Name;
                Report($"方案含 {Current.Keys.Length} 条规则。套用仅改变勾选，修复前请核对。");
            }
            UpdateSelection();
        }

        private void UseProfile_Click(object sender, RoutedEventArgs e)
        {
            var selected = Current;
            if (review == null || selected == null || Editing) return;
            // A stale or unreadable profile must not leave the default "all"
            // selection enabled after the user tries to narrow the scope.
            SelectRules_Click(clearRules, e);
            if (!Ready(review, snapshot)) return;
            WithStorage(() =>
            {
                store.Verify(selected);
                if (!BatchRuleProfiles.MatchesJournal(selected))
                {
                    Report("期刊与方案不符或规则无法核实。已清空勾选，请切换期刊后重新扫描。", true);
                    return;
                }
                var remaining = new HashSet<string>(selected.Keys, StringComparer.Ordinal);
                var keys = new HashSet<string>(remaining, StringComparer.Ordinal);
                foreach (var choice in choices)
                {
                    choice.Selected = choice.ProfileKey != null && keys.Contains(choice.ProfileKey);
                    if (choice.Selected) remaining.Remove(choice.ProfileKey);
                }
                appliedProfile = selected;
                RememberDraft();
                rules.Items.Refresh();
                UpdateSelection();
                int matched = selected.Keys.Length - remaining.Count;
                profiles.Header = $"常用方案 · 已匹配 {matched}/{selected.Keys.Length} 条";
                Report(remaining.Count == 0 ? "已勾选方案中的全部规则，请核对下方示例。" :
                    $"已勾选 {matched} 条，另有 {remaining.Count} 条未匹配。", remaining.Count > 0);
                if (remaining.Count == 0) return;
                unmatchedDetails.Text = string.Join(Environment.NewLine, remaining.Select(BatchRuleProfiles.UnmatchedReason));
                unmatched.Visibility = Visibility.Visible;
            });
        }

        private void EditProfile_Click(object sender, RoutedEventArgs e)
        {
            if (review == null || Editing) return;
            editing = sender == newProfile ? null : Current;
            deleting = sender == deleteProfile;
            if (sender != newProfile && editing == null) return;
            int count = CheckedIds().Count;
            if (!deleting && !Reusable()) return;
            profilePrompt.Text = deleting ? $"删除方案“{editing.Name}”？本次勾选将保留。" :
                editing == null ? $"为选中的 {count} 条规则命名" :
                $"将原有 {editing.Keys.Length} 条规则替换为本次勾选的 {count} 条。";
            profileName.Text = editing?.Name ?? "";
            profileName.Visibility = deleting ? Visibility.Collapsed : Visibility.Visible;
            confirmProfile.Content = deleting ? "确认删除" : editing == null ? "保存" : "确认更新";
            profileEditor.Visibility = Visibility.Visible;
            profileActions.Visibility = Visibility.Collapsed;
            rules.IsEnabled = false;
            UpdateSelection();
            Report(deleting ? "删除后无法撤销。" : "仅保存名称和规则标识。筛选条件和单项跳过仅本次有效。");
            if (deleting) cancelProfile.Focus();
            else { profileName.Focus(); profileName.SelectAll(); }
        }

        private void EndEdit()
        {
            editing = null;
            deleting = false;
            profileName.Clear();
            profileEditor.Visibility = Visibility.Collapsed;
            profileActions.Visibility = Visibility.Visible;
            rules.IsEnabled = true;
            UpdateSelection();
        }

        private void CancelProfile_Click(object sender, RoutedEventArgs e)
        {
            EndEdit();
            Report("未更改方案。");
            newProfile.Focus();
        }

        private void ProfileEditor_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape) { e.Handled = true; CancelProfile_Click(sender, e); }
            else if (e.Key == Key.Enter && profileName.IsKeyboardFocused)
            { e.Handled = true; ConfirmProfile_Click(sender, e); }
        }

        private void ConfirmProfile_Click(object sender, RoutedEventArgs e)
        {
            if (!Editing || review == null) return;
            WithStorage(() =>
            {
                BatchRuleProfiles.Profile saved = null;
                if (deleting) store.Delete(editing);
                else
                {
                    if (!Ready(review, snapshot) || !Reusable()) return;
                    saved = store.Save(profileName.Text, choices.Where(c => c.Selected).Select(c => c.ProfileKey)
                        .Distinct(StringComparer.Ordinal), editing);
                }
                appliedProfile = null;
                EndEdit();
                profiles.Header = "常用方案";
                LoadProfiles(saved?.Revision);
                Report(saved == null ? "已删除方案，本次勾选保持不变。" : $"已保存“{saved.Name}”。");
                if (saved == null) newProfile.Focus(); else profileList.Focus();
            });
        }
    }
}

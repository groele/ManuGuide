using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void JournalSearch_Changed(object sender, TextChangedEventArgs e)
        {
            if (journalRuleList?.ItemsSource == null || loadingJournal) return;
            string query = journalSearch.Text.Trim();
            loadingJournal = true;
            try
            {
                journalRuleList.Items.Filter = query.Length == 0 ? (Predicate<object>)null : value =>
                {
                    var row = (JournalRow)value;
                    return row.Label.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0 ||
                        row.Rule.Note.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;
                };
                var selected = journalRuleList.Items.Cast<JournalRow>().FirstOrDefault(x => x.Rule.Id == editingRuleId);
                journalRuleList.SelectedItem = selected;
                journalRulesHeading.Content = query.Length == 0 ? $"表述规则 ({journalRuleList.Items.Count})" :
                    $"匹配 {journalRuleList.Items.Count} 条";
            }
            finally { loadingJournal = false; }
        }

        private void JournalRule_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (loadingJournal || !(journalRuleList.SelectedItem is JournalRow row)) return;
            if (!CanChangeManualRule())
            {
                loadingJournal = true;
                journalRuleList.SelectedItem = e.RemovedItems.Count > 0 ? e.RemovedItems[0] : null;
                loadingJournal = false;
                return;
            }
            LoadRule(row.Rule);
        }

        private void AddJournalRule_Click(object sender, RoutedEventArgs e)
        {
            if (!CanChangeManualRule()) return;
            if (PickedJournal == null) return;
            journalRuleList.SelectedIndex = -1;
            LoadRule(null);
            journalSource.Focus();
        }

        private void LoadRule(JournalRule rule)
        {
            loadingJournal = true;
            editingRuleId = rule?.Id;
            btnRemoveRule.IsEnabled = rule != null;
            journalRuleMode.Text = rule == null ? "新增规则" : "编辑规则";
            var r = rule ?? new JournalRule { Category = "特定表述" };
            journalCategory.Text = r.Category;
            int mode = 0;
            if (!r.MatchCase && !string.IsNullOrEmpty(r.Replacement))
                mode = r.Replacement == r.Source ? 1 : r.Replacement == r.Source.ToUpperInvariant() ? 2 :
                    r.Replacement == r.Source.ToLowerInvariant() ? 3 : 0;
            journalCase.SelectedIndex = mode;
            journalSource.Text = r.Source;
            journalReplacement.Text = r.Replacement;
            journalReplacement.IsReadOnly = mode != 0;
            journalItalic.SelectedIndex = r.Italic == null ? 0 : r.Italic.Value ? 1 : 2;
            journalNote.Text = r.Note;
            journalMatchCase.IsEnabled = mode == 0;
            journalMatchCase.IsChecked = r.MatchCase;
            journalWholeWord.IsChecked = r.WholeWord;
            journalRuleEnabled.IsChecked = r.Enabled;
            journalAllowFix.IsChecked = r.AllowFix;
            initialRule = r;
            loadingJournal = false;
            UpdateJournalPermission();
        }

        private void JournalCase_Changed(object sender, SelectionChangedEventArgs e) => SetJournalCase();

        private void JournalSource_Changed(object sender, TextChangedEventArgs e)
        {
            SetJournalCase();
            PreviewJournalRule();
        }

        private void JournalFlag_Changed(object sender, RoutedEventArgs e) => PreviewJournalRule();

        private void PreviewJournalRule()
        {
            if (loadingJournal || journalPreview == null) return;
            var text = journalReplacement.Text.Length > 0 ? journalReplacement.Text : journalSource.Text;
            var mode = journalRuleEnabled.IsChecked != true ? "已停用" : journalAllowFix.IsChecked == true ? "可修复" : "仅提示";
            var style = journalItalic.SelectedIndex == 1 ? "斜体" : journalItalic.SelectedIndex == 2 ? "正体" : "";
            journalPreview.Inlines.Clear();
            journalPreview.Inlines.Add(mode + (style.Length == 0 ? "" : " · " + style) + "　");
            var preview = new System.Windows.Documents.Run(text)
            {
                FontStyle = journalItalic.SelectedIndex == 1 ? FontStyles.Italic : FontStyles.Normal
            };
            preview.SetResourceReference(System.Windows.Documents.TextElement.ForegroundProperty, "PaneText");
            journalPreview.Inlines.Add(preview);
            journalPreview.ToolTip = text;
        }

        private void SetJournalCase()
        {
            if (loadingJournal || journalCase == null || journalMatchCase == null) return;
            bool derive = journalCase.SelectedIndex > 0;
            journalMatchCase.IsEnabled = !derive;
            journalReplacement.IsReadOnly = derive;
            if (!derive) return;
            journalMatchCase.IsChecked = false;
            string text = journalSource.Text;
            journalReplacement.Text = journalCase.SelectedIndex == 2 ? text.ToUpperInvariant()
                : journalCase.SelectedIndex == 3 ? text.ToLowerInvariant() : text;
        }

        private void JournalReplacement_Changed(object sender, TextChangedEventArgs e) => UpdateJournalPermission();

        private void JournalItalic_Changed(object sender, SelectionChangedEventArgs e) => UpdateJournalPermission();

        private void UpdateJournalPermission()
        {
            if (journalAllowFix == null || loadingJournal) return;
            journalAllowFix.IsEnabled = journalItalic.SelectedIndex > 0 ||
                !string.IsNullOrWhiteSpace(journalReplacement.Text);
            if (!journalAllowFix.IsEnabled) journalAllowFix.IsChecked = false;
            PreviewJournalRule();
        }

        private void ReadJournalSource_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var range = WordHost.Selection.Range;
                if (range.End <= range.Start || range.End - range.Start > 130)
                    throw new InvalidOperationException("请先在 Word 中选择 1–128 个字符的单行表述。");
                var text = (range.Text ?? "").TrimEnd('\r', '\a');
                if (string.IsNullOrWhiteSpace(text) || text.Length > 128 || text.Any(char.IsControl))
                    throw new InvalidOperationException("请选取单行文字，最多 128 个字符，不能包含制表符或换行。");
                journalSource.Text = text;
                journalReplacement.Focus();
            }
            catch (Exception ex) { JournalError(ex.Message); }
        }

        private void SaveJournalRule_Click(object sender, RoutedEventArgs e)
        {
            var settings = SettingsManager.CreateReadSnapshot();
            if (JournalConflict(settings, checkRule: true)) { ShowJournalConflict(); return; }
            var journal = FindSelected(settings);
            if (journal == null) return;
            var rule = ReadJournalRule();
            int index = journal.Rules.FindIndex(x => x.Id == rule.Id);
            if (journal.Rules.Any(x => x.Id != rule.Id && x.Category == rule.Category &&
                x.MatchCase == rule.MatchCase && x.WholeWord == rule.WholeWord &&
                string.Equals(x.Source, rule.Source, rule.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase)))
            {
                JournalError("同一类型中已有相同的匹配条件，请直接编辑原规则。");
                return;
            }
            if (index < 0) journal.Rules.Add(rule);
            else journal.Rules[index] = rule;
            if (CommitJournal(settings, journal.Id, rule.Id, SavedJournalPart.Manual))
                ShowToast(IsPickedActive ? "规则已保存。重新检查后生效。" : "规则已保存，启用该期刊后生效。");
        }

        private void DeleteJournalRule_Click(object sender, RoutedEventArgs e)
        {
            if (editingRuleId == null || !ConfirmJournal("删除选中的表述规则？")) return;
            var settings = SettingsManager.CreateReadSnapshot();
            if (JournalConflict(settings, checkRule: true)) { ShowJournalConflict(); return; }
            var journal = FindSelected(settings);
            if (journal == null) return;
            journal.Rules.RemoveAll(r => r.Id == editingRuleId);
            CommitJournal(settings, journal.Id, saved: SavedJournalPart.Manual);
        }

        private bool HasManualDraft => initialRule != null && !SameRule(ReadJournalRule(), initialRule);

        private void JournalTemplate_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (renamingJournal || !(journalTemplate.SelectedItem is ManuscriptProfile choice)) return;
            journalTemplateHint.Text = choice.Description;
            var previous = e.RemovedItems.Count > 0 ? e.RemovedItems[0] as ManuscriptProfile : null;
            if (string.IsNullOrWhiteSpace(journalName.Text) || previous?.Title == journalName.Text)
                journalName.Text = choice.Source.Length == 0 ? "" : choice.Title;
        }

        private void NewJournal_Click(object sender, RoutedEventArgs e)
        {
            if (CanLeaveRule()) BeginNaming(false);
        }

        private void RenameJournal_Click(object sender, RoutedEventArgs e)
        {
            if (PickedJournal != null && CanLeaveRule()) BeginNaming(true);
        }

        private void CancelJournalName_Click(object sender, RoutedEventArgs e) => RefreshJournalPage(discard: true);

        private void SaveJournalName_Click(object sender, RoutedEventArgs e)
        {
            var settings = SettingsManager.CreateReadSnapshot();
            if (JournalConflict(settings)) { ShowJournalConflict(); return; }
            var item = renamingJournal ? FindSelected(settings) : new JournalStandard();
            if (item == null) return;
            item.Name = journalName.Text.Trim();
            item.GuidelineSource = journalGuidelineSource.Text.Trim();
            item.GuidelineRevision = journalGuidelineRevision.Text.Trim();
            item.ReviewedOn = journalReviewedOn.Text.Trim();
            try { JournalStandards.ValidateProvenance(item); }
            catch (System.IO.InvalidDataException ex)
            {
                journalProvenance.IsExpanded = true;
                JournalError(ex.Message);
                return;
            }
            if (!renamingJournal)
            {
                var template = journalTemplate.SelectedItem as ManuscriptProfile;
                item.RuleScript = template?.Source ?? "";
                item.ScriptEnabled = item.RuleScript.Length > 0;
                item.ScriptAllowFix = false;
                settings.JournalStandards.Add(item);
                settings.ActiveJournalId = item.Id;
                journalTabs.SelectedIndex = item.ScriptEnabled ? 2 : 0;
            }
            if (CommitJournal(settings, item.Id)) ShowToast(renamingJournal ? "期刊资料已更新。" : "已创建并启用期刊规范。");
        }

        private JournalStandard FindSelected(PluginSettings settings) =>
            settings.JournalStandards.FirstOrDefault(j => j.Id == PickedJournal?.Id);

        private bool CommitJournal(PluginSettings settings, string id, string ruleId = null,
            SavedJournalPart saved = SavedJournalPart.All)
        {
            if (!IsIdle) return false;
            committingJournal = true;
            try
            {
                if (!SettingsManager.TrySave(settings, out var error)) { JournalError(error); return false; }
            }
            finally { committingJournal = false; }
            RefreshJournalPage(id, ruleId, true, saved);
            return true;
        }

        private void SwitchJournal_Click(object sender, RoutedEventArgs e)
        {
            if (PickedJournal == null || !CanLeaveRule()) return;
            var settings = SettingsManager.CreateReadSnapshot();
            settings.ActiveJournalId = IsPickedActive ? "" : PickedJournal.Id;
            if (CommitJournal(settings, PickedJournal.Id, editingRuleId))
                ShowToast(IsPickedActive ? "已启用所选期刊规范。" : "已停用期刊规范，规则和版式仍保留。");
        }

        private void DeleteJournal_Click(object sender, RoutedEventArgs e)
        {
            if (PickedJournal == null || !ConfirmJournal($"删除“{PickedJournal.Name}”及其所有规则和版式？")) return;
            var settings = SettingsManager.CreateReadSnapshot();
            settings.JournalStandards.RemoveAll(j => j.Id == PickedJournal.Id);
            if (IsPickedActive) settings.ActiveJournalId = "";
            CommitJournal(settings, settings.ActiveJournalId);
        }

        private void DuplicateJournal_Click(object sender, RoutedEventArgs e)
        {
            if (PickedJournal != null && CanLeaveRule()) ImportJournal(PickedJournal);
        }

        private void ImportJournal(JournalStandard journal)
        {
            try
            {
                var settings = SettingsManager.CreateReadSnapshot();
                var added = JournalStandards.ImportCopy(settings, journal);
                if (CommitJournal(settings, added.Id)) ShowToast("已复制为未启用的方案。修复需重新授权。");
            }
            catch (Exception ex) { JournalError(ex.Message); }
        }

        private const string JournalFilter = "ManuGuide 期刊规范 (*.json)|*.json";

        private void ImportJournal_Click(object sender, RoutedEventArgs e)
        {
            var picker = new OpenFileDialog { Filter = JournalFilter, Title = "导入期刊规范副本" };
            if (!IsIdle || picker.ShowDialog() != true) return;
            try { PreviewJournalRevision(JournalFile.Read(picker.FileName)); }
            catch (Exception ex) { JournalError(System.IO.Path.GetFileName(picker.FileName) + "\n" + ex.Message); }
        }

        private void JournalVersions_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || PickedJournal == null) return;
            if (HasJournalDraft) { JournalError("请先保存或放弃编辑中的草稿，再保留和恢复版本。"); return; }
            try { PreviewJournalRevision(null); }
            catch (Exception ex) { JournalError(ex.Message); }
        }

        private void PreviewJournalRevision(JournalStandard external)
        {
            var settings = SettingsManager.CreateReadSnapshot();
            var selected = FindSelected(settings);
            if (selected == null && (external == null || PickedJournal != null)) { ShowJournalConflict(); return; }
            var candidate = JournalRevisionDialog.Show(this, settings, selected, external);
            // The modal preview never modifies the settings snapshot. Do not reread the
            // file here. TrySave will reject any settings revision changed in another pane.
            if (candidate == null || !IsIdle || !CanLeaveRule()) return;
            settings.JournalStandards.Add(candidate);
            if (CommitJournal(settings, candidate.Id))
                ShowToast("已添加未启用的独立副本。启用后检查，修复需另行授权。");
        }

        private void ExportJournal_Click(object sender, RoutedEventArgs e)
        {
            if (PickedJournal == null) return;
            var picker = new SaveFileDialog { Filter = JournalFilter, Title = "导出已保存的期刊规范",
                FileName = "ManuGuide-" + string.Concat(PickedJournal.Name.Split(System.IO.Path.GetInvalidFileNameChars())) + ".json" };
            if (picker.ShowDialog() != true) return;
            try
            {
                JournalFile.Write(picker.FileName, PickedJournal);
                ShowToast(PickedJournal.HasProvenance ? "已导出期刊规范及来源资料。" : "已导出期刊规则和版式。");
            }
            catch (Exception ex) { JournalError(ex.Message); }
        }

        private void JournalTab_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (journalRuleFields == null || journalFormatFields == null || journalScriptFields == null) return;
            journalRuleFields.Visibility = journalTabs.SelectedIndex == 0 ? Visibility.Visible : Visibility.Collapsed;
            journalFormatFields.Visibility = journalTabs.SelectedIndex == 1 ? Visibility.Visible : Visibility.Collapsed;
            journalScriptFields.Visibility = journalTabs.SelectedIndex == 2 ? Visibility.Visible : Visibility.Collapsed;
            if (!loadingJournal) journalScroll.ScrollToTop();
        }

        private void JournalFormat_Changed(object sender, SelectionChangedEventArgs e) =>
            btnOpenFormat.IsEnabled = IsPickedActive && journalFormats.SelectedItem != null;

        private void BeginJournalFormat_Click(object sender, RoutedEventArgs e)
        {
            if (IsPickedActive) BeginJournalFormat();
        }

        private void OpenJournalFormat_Click(object sender, RoutedEventArgs e)
        {
            if (IsPickedActive && journalFormats.SelectedItem is string name) OpenJournalFormat(name);
        }

        private async void ScanJournal_Click(object sender, RoutedEventArgs e) => await RunJournalScanAsync();

        internal async System.Threading.Tasks.Task<bool> RunJournalScanAsync()
        {
            if (!IsPickedActive || !IsIdle || !btnScanJournal.IsEnabled) return false;
            if (HasJournalDraft && !ConfirmJournal("当前有未保存的内容。仅用已保存的期刊规范检查文稿？")) return false;
            ShowPanel("active");
            return await RunScanAsync("custom");
        }

        private JournalRule ReadJournalRule() => new JournalRule
        {
            Id = editingRuleId ?? Guid.NewGuid().ToString("N"),
            Category = journalCategory.Text.Trim(), Source = journalSource.Text,
            Replacement = journalReplacement.Text, Note = journalNote.Text.Trim(),
            Enabled = journalRuleEnabled.IsChecked == true, WholeWord = journalWholeWord.IsChecked == true,
            MatchCase = journalMatchCase.IsChecked == true, AllowFix = journalAllowFix.IsChecked == true,
            Italic = journalItalic.SelectedIndex == 0 ? (bool?)null : journalItalic.SelectedIndex == 1
        };
    }
}

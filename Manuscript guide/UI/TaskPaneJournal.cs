using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private sealed class JournalRow
        {
            internal JournalRule Rule;
            public string Label => (Rule.Enabled ? "" : "[停用] ") + Rule.Category + " · " + Rule.Source +
                (Rule.Replacement.Length == 0 || Rule.Source == Rule.Replacement ? "" : " → " + Rule.Replacement) +
                (Rule.Italic == null ? "" : Rule.Italic.Value ? "  斜体" : "  正体");
        }

        private bool loadingJournal, renamingJournal, committingJournal;
        private string initialJournalName;
        private JournalStandard displayedJournal;
        private string editingRuleId;
        private JournalRule initialRule;
        private JournalStandard PickedJournal => journalPicker.SelectedItem as JournalStandard;
        private bool IsPickedActive => PickedJournal != null && PickedJournal.Id == SettingsManager.Current.ActiveJournalId;

        private void RefreshJournalBadge()
        {
            var active = JournalStandards.Active(SettingsManager.Current);
            journalBadge.Text = active?.Name ?? "未启用";
            journalBadge.ToolTip = active?.Name;
            txtScanScope.Text = $"全文或所选正文 · {DiagnosticModuleRegistry.FullScanModuleCount} 项检查";
        }

        private void OpenJournal_Click(object sender, RoutedEventArgs e) => ShowPanel("journal");

        private static bool SameRule(JournalRule a, JournalRule b) =>
            a != null && b != null && a.Category == b.Category && a.Source == b.Source &&
            a.Replacement == b.Replacement && a.Note == b.Note && a.MatchCase == b.MatchCase &&
            a.WholeWord == b.WholeWord && a.AllowFix == b.AllowFix && a.Enabled == b.Enabled && a.Italic == b.Italic;

        private bool NamingJournal => journalNaming.Visibility == Visibility.Visible;
        private bool HasManualDraft => initialRule != null && !SameRule(ReadJournalRule(), initialRule);
        private bool HasProvenanceDraft
        {
            get
            {
                var original = renamingJournal ? displayedJournal : null;
                return journalGuidelineSource.Text != (original?.GuidelineSource ?? "") ||
                    journalGuidelineRevision.Text != (original?.GuidelineRevision ?? "") ||
                    journalReviewedOn.Text != (original?.ReviewedOn ?? "");
            }
        }
        private bool HasJournalDraft => NamingJournal
            ? initialJournalName != null && (journalName.Text != initialJournalName || HasProvenanceDraft ||
                (!renamingJournal && journalTemplate.SelectedIndex > 0))
            : HasManualDraft || HasScriptDraft;

        private bool JournalConflict(PluginSettings current, bool checkRule = false, bool checkScript = false)
        {
            if (displayedJournal == null || (NamingJournal && !renamingJournal)) return false;
            var latest = current.JournalStandards.FirstOrDefault(j => j.Id == displayedJournal.Id);
            if (latest == null || latest.Name != displayedJournal.Name) return true;
            if (NamingJournal) return !latest.SameProvenance(displayedJournal);
            if ((checkScript || HasScriptDraft) && (latest.RuleScript != displayedJournal.RuleScript ||
                latest.ScriptEnabled != displayedJournal.ScriptEnabled || latest.ScriptAllowFix != displayedJournal.ScriptAllowFix))
                return true;
            if (editingRuleId == null || (!checkRule && !HasManualDraft)) return false;
            return !SameRule(latest.Rules.FirstOrDefault(r => r.Id == editingRuleId), initialRule);
        }

        private void ShowJournalConflict()
        {
            journalStatus.Text = "期刊、规则或脚本已更新。草稿仍保留，请复制或另存后刷新。";
            btnDiscardJournalDraft.Visibility = Visibility.Visible;
            btnJournalAudit.Visibility = Visibility.Collapsed;
            btnScanJournal.IsEnabled = btnSwitchJournal.IsEnabled = false;
            btnNewFormat.IsEnabled = btnOpenFormat.IsEnabled = false;
        }

        private void DiscardJournalDraft_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            RefreshJournalPage(discard: true);
            ShowToast("已载入当前保存的期刊规范。");
        }

        private enum SavedJournalPart { All, Manual, Script }

        private void RefreshJournalPage(string id = null, string ruleId = null, bool discard = false,
            SavedJournalPart saved = SavedJournalPart.All)
        {
            var settings = SettingsManager.Current;
            bool keep = !discard && HasJournalDraft;
            if (keep && JournalConflict(settings)) { ShowJournalConflict(); return; }
            btnDiscardJournalDraft.Visibility = Visibility.Collapsed;
            string wanted = id ?? displayedJournal?.Id;
            var selected = settings.JournalStandards.FirstOrDefault(x => x.Id == wanted)
                ?? JournalStandards.Active(settings) ?? settings.JournalStandards.FirstOrDefault();
            loadingJournal = true;
            try
            {
                journalPicker.ItemsSource = settings.JournalStandards;
                journalPicker.SelectedItem = selected;
            }
            finally { loadingJournal = false; }
            if (keep && NamingJournal)
            {
                journalPicker.IsEnabled = selected != null;
                btnCancelJournalName.Visibility = selected == null ? Visibility.Collapsed : Visibility.Visible;
                journalStatus.Text = "已保留尚未保存的期刊资料。";
                return;
            }
            bool sameJournal = selected != null && selected.Id == displayedJournal?.Id;
            // The two editors are independent. Saving one must not silently submit or
            // clear the other, and no draft may travel to a different journal.
            bool keepRule = sameJournal && (keep || saved == SavedJournalPart.Script) && HasManualDraft;
            bool keepScript = sameJournal && (keep || saved == SavedJournalPart.Manual) && HasScriptDraft;
            LoadJournal(selected, ruleId ?? (sameJournal ? editingRuleId : null), keepRule, keepScript);
        }

        private void LoadJournal(JournalStandard journal, string ruleId, bool keepDraft, bool keepScript)
        {
            bool sameJournal = journal != null && journal.Id == displayedJournal?.Id;
            displayedJournal = journal;
            loadingJournal = true;
            if (!sameJournal) journalScroll.ScrollToTop();
            journalPicker.IsEnabled = journal != null;
            btnSwitchJournal.IsEnabled = journal != null;
            btnSwitchJournal.Content = IsPickedActive ? "停用" : "启用";
            journalNaming.Visibility = Visibility.Collapsed;
            journalTools.Visibility = Visibility.Visible;
            var active = JournalStandards.Active(SettingsManager.Current);
            int enabled = journal == null ? 0 : JournalStandards.Effective(journal).Rules.Count(r => r.Enabled);
            int policyCount = journal?.PolicyForSubmission().Entries.Count ?? 0;
            if (IsPickedActive)
            {
                var summary = new List<string> { "已启用" };
                if (enabled > 0 || policyCount == 0) summary.Add($"{enabled} 条有效规则");
                if (journal.Formats.Count > 0 || policyCount == 0) summary.Add($"{journal.Formats.Count} 套版式");
                if (policyCount > 0) summary.Add($"{policyCount} 项投稿要求");
                journalStatus.Text = string.Join(" · ", summary);
            }
            else journalStatus.Text = active == null ? "当前未启用期刊规范" : "当前使用 " + active.Name;
            btnScanJournal.IsEnabled = IsPickedActive && enabled != 0;
            btnJournalAudit.Visibility = IsPickedActive && policyCount > 0 ? Visibility.Visible : Visibility.Collapsed;
            if (!keepDraft) initialRule = null;
            if (journal == null)
            {
                LoadScript(null);
                loadingJournal = false;
                BeginNaming(false);
                return;
            }
            journalRulesHeading.Content = journal.Rules.Count > 9 ? $"规则 ({journal.Rules.Count})" : $"表述规则 ({journal.Rules.Count})";
            journalFormatsHeading.Content = journal.Formats.Count > 9 ? $"版式 ({journal.Formats.Count})" : $"排版方案 ({journal.Formats.Count})";
            var rows = journal.Rules.Select(rule => new JournalRow { Rule = rule }).ToList();
            if (!sameJournal || rows.Count <= 6) journalSearch.Clear();
            if (journalRuleList.ItemsSource != null && journalRuleList.Items.Filter != null)
                journalRuleList.Items.Filter = null;
            journalSearchBox.Visibility = rows.Count > 6 ? Visibility.Visible : Visibility.Collapsed;
            journalRuleList.Visibility = rows.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
            journalExample.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            journalRuleList.ItemsSource = rows;
            journalRuleList.SelectedItem = rows.FirstOrDefault(r => r.Rule.Id == ruleId) ??
                (keepDraft ? null : rows.FirstOrDefault());
            if (journalRuleList.SelectedItem != null) journalRuleList.ScrollIntoView(journalRuleList.SelectedItem);
            if (!keepDraft) journalCategory.ItemsSource = journal.Rules.Select(x => x.Category)
                .Concat(new[] { "特定表述", "术语", "缩略语", "大小写", "变量与单位", "图表引用" })
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            RefreshJournalFormatList();
            if (!keepScript) LoadScript(journal);
            loadingJournal = false;
            if (!keepDraft) LoadRule((journalRuleList.SelectedItem as JournalRow)?.Rule);
            if (journalSearch.Text.Length > 0) JournalSearch_Changed(null, null);
        }

        private void RefreshJournalFormatList()
        {
            var names = PickedJournal?.Formats.Keys.OrderBy(x => x, StringComparer.CurrentCultureIgnoreCase).ToList();
            journalFormats.ItemsSource = names;
            journalFormats.SelectedIndex = names?.Count > 0 ? 0 : -1;
            btnNewFormat.IsEnabled = IsPickedActive;
            btnOpenFormat.IsEnabled = IsPickedActive && journalFormats.SelectedItem != null;
            journalFormatHint.Text = !IsPickedActive ? "启用此期刊后，可新增或打开版式。" :
                names?.Count > 0 ? "在排版页可更新或删除已保存的版式。" : "可从现有选区取样，或从内置方案开始。";
        }

        private void JournalSelection_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (loadingJournal || PickedJournal == null) return;
            if (!CanLeaveRule())
            {
                loadingJournal = true;
                journalPicker.SelectedItem = e.RemovedItems.Count > 0 ? e.RemovedItems[0] : null;
                loadingJournal = false;
                return;
            }
            RefreshJournalPage(PickedJournal.Id, discard: true);
        }

        private bool ConfirmJournal(string prompt) => ConfirmDiscard(prompt, "期刊规范");

        private bool CanLeaveRule() => !HasJournalDraft || ConfirmJournal(NamingJournal
            ? "放弃尚未保存的期刊资料？" : HasScriptDraft ? "放弃尚未保存的脚本及规则改动？" : "放弃尚未保存的规则改动？");

        private bool CanChangeManualRule() => btnDiscardJournalDraft.Visibility != Visibility.Visible &&
            (!HasManualDraft || ConfirmJournal("放弃尚未保存的表述规则改动？"));

        private void JournalError(string message) =>
            ShowNotice(message, "期刊规范", MessageBoxButton.OK, MessageBoxImage.Information);

        private void BeginNaming(bool rename)
        {
            renamingJournal = rename;
            journalTemplatePanel.Visibility = rename ? Visibility.Collapsed : Visibility.Visible;
            journalTemplate.ItemsSource = ManuscriptProfile.Choices;
            journalTemplate.SelectedIndex = 0;
            journalName.Text = initialJournalName = rename ? PickedJournal.Name : "";
            var original = rename ? PickedJournal : null;
            journalGuidelineSource.Text = original?.GuidelineSource ?? "";
            journalGuidelineRevision.Text = original?.GuidelineRevision ?? "";
            journalReviewedOn.Text = original?.ReviewedOn ?? "";
            journalProvenance.IsExpanded = original?.HasProvenance == true;
            btnSaveJournalName.Content = rename ? "保存资料" : "保存并启用";
            btnCancelJournalName.Visibility = PickedJournal == null ? Visibility.Collapsed : Visibility.Visible;
            journalTools.Visibility = Visibility.Collapsed;
            journalNaming.Visibility = Visibility.Visible;
            btnJournalAudit.Visibility = Visibility.Collapsed;
            btnSwitchJournal.IsEnabled = btnScanJournal.IsEnabled = false;
            journalName.Focus();
            journalName.SelectAll();
        }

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

        private JournalRule ReadJournalRule() => new JournalRule
        {
            Id = editingRuleId ?? Guid.NewGuid().ToString("N"),
            Category = journalCategory.Text.Trim(), Source = journalSource.Text,
            Replacement = journalReplacement.Text, Note = journalNote.Text.Trim(),
            Enabled = journalRuleEnabled.IsChecked == true, WholeWord = journalWholeWord.IsChecked == true,
            MatchCase = journalMatchCase.IsChecked == true, AllowFix = journalAllowFix.IsChecked == true,
            Italic = journalItalic.SelectedIndex == 0 ? (bool?)null : journalItalic.SelectedIndex == 1
        };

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
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;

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
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private const int ScriptSourceLimit = JournalScriptFile.MaxLength;
        private int[] scriptPreviewLines = Array.Empty<int>();
        private const string ScriptFilter = "ManuGuide 规则脚本 (*.mgs)|*.mgs";
        private bool settingScript;
        private string savedScriptText = "";

        private bool HasScriptDraft => displayedJournal != null && journalScriptSource != null &&
            (journalScriptSource.Text != savedScriptText ||
             (journalScriptEnabled.IsChecked == true) != displayedJournal.ScriptEnabled ||
             (journalScriptAllowFix.IsChecked == true) != displayedJournal.ScriptAllowFix);

        private void ScriptMessage(string text, bool error = false)
        {
            journalScriptStatus.Text = text;
            journalScriptStatus.SetResourceReference(TextBlock.ForegroundProperty, error ? "PaneWarning" : "PaneSecondary");
        }

        private void LoadScript(JournalStandard journal)
        {
            SetScriptEditor(journal?.RuleScript ?? "", journal?.ScriptEnabled == true, journal?.ScriptAllowFix == true);
            // TextBox may canonicalize line endings. Compare the next edit to the displayed representation.
            savedScriptText = journalScriptSource.Text;
            if (journal?.ScriptEnabled == true)
                ShowScriptRows(JournalStandards.Effective(journal).Rules.Skip(journal.Rules.Count).ToList(), "已启用", journal.PolicyForSubmission());
            else ScriptMessage(savedScriptText.Length == 0
                ? "可先载入示例，预览词表如何生成规则。" : "脚本已停用。可编辑和预览，不参与检查。");
        }

        private void SetScriptEditor(string source, bool enabled, bool allowFix)
        {
            settingScript = true;
            try
            {
                // Undo in a newly selected journal must not bring back a different journal's source.
                journalScriptSource.IsUndoEnabled = false;
                journalScriptSource.Text = source;
                journalScriptSource.CaretIndex = 0;
                journalScriptEnabled.IsChecked = enabled;
                journalScriptAllowFix.IsChecked = enabled && allowFix;
            }
            finally
            {
                journalScriptSource.IsUndoEnabled = true;
                settingScript = false;
            }
            RefreshScriptOptions(false);
        }

        private void ScriptSource_Changed(object sender, TextChangedEventArgs e) => RefreshScriptOptions(true);
        private void ScriptOptions_Changed(object sender, RoutedEventArgs e) => RefreshScriptOptions(false);

        private void RefreshScriptOptions(bool sourceChanged)
        {
            if (settingScript || journalScriptPreview == null) return;
            string source = journalScriptSource.Text;
            bool empty = string.IsNullOrWhiteSpace(source);
            bool tooLong = source.Length > ScriptSourceLimit;
            bool revoked = journalScriptAllowFix.IsChecked == true && (sourceChanged || journalScriptEnabled.IsChecked != true);
            settingScript = true;
            try
            {
                if (empty) journalScriptEnabled.IsChecked = false;
                journalScriptAllowFix.IsEnabled = journalScriptEnabled.IsChecked == true && !tooLong;
                if (sourceChanged || !journalScriptAllowFix.IsEnabled) journalScriptAllowFix.IsChecked = false;
            }
            finally { settingScript = false; }
            // Do not use TextBox.MaxLength: a truncated paste can still be a syntactically valid program.
            journalScriptCount.Text = $"{source.Length} / {ScriptSourceLimit}";
            btnScriptPreview.IsEnabled = !empty && !tooLong;
            btnScriptSaveAs.IsEnabled = !empty && !tooLong;
            btnScriptSave.IsEnabled = !tooLong;
            journalScriptPreview.ItemsSource = null;
            journalScriptPreview.Visibility = Visibility.Collapsed;
            if (tooLong) ScriptMessage("文本已完整保留。请缩短到 32768 个字符以内再预览或保存。", true);
            else if (empty) ScriptMessage("保存空白内容将清除脚本，保留手工规则和版式。");
            else if (revoked) ScriptMessage("已取消修复授权。请先预览，再按需重新勾选。");
            else ScriptMessage(journalScriptEnabled.IsChecked == true
                ? "请预览生成项，保存后生效。" : "脚本将停用。保存后保留源文，不参与检查。");
        }

        private void ShowScriptRows(List<JournalRule> rows, string mode, SubmissionPolicy policy)
        {
            scriptPreviewLines = rows.Select(r => r.ScriptLine).Concat(policy.Entries.Select(p => p.Line)).ToArray();
            var conflict = Scanners.JournalScanner.PreviewConflicts(
                (displayedJournal?.Rules ?? new List<JournalRule>()).Concat(rows));
            int blocked = rows.Count(r => conflict(r.Id));
            journalScriptPreview.ItemsSource = rows.Select(r =>
                (conflict(r.Id) ? "冲突" : r.AllowFix ? "可修复" : "仅提示") + " · " +
                new JournalRow { Rule = r }.Label +
                (r.Source == r.Replacement && !r.MatchCase ? "  固定大小写" : "")).Concat(policy.Entries.Select(p => "投稿 · " + p.Label)).ToArray();
            journalScriptPreview.Visibility = scriptPreviewLines.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
            if (rows.Count == 0 && policy.Entries.Count > 0)
            {
                ScriptMessage($"{mode} · {policy.Entries.Count} 项投稿要求。仅用于投稿核验。", false);
                return;
            }
            ScriptMessage($"{mode} · 生成 {rows.Count} 条，允许修复 {rows.Count(r => r.AllowFix) - blocked} 条。" +
                (policy.Entries.Count > 0 ? $"投稿要求 {policy.Entries.Count} 项。" : "") +
                (blocked > 0 ? $"有 {blocked} 条冲突，请人工核对。" : ""), blocked > 0);
        }

        private void SelectScriptLine(int line)
        {
            if (line < 1) return;
            string source = journalScriptSource.Text;
            int start = 0;
            for (int i = 1; i < line; ++i)
            {
                while (start < source.Length && source[start] != '\n' && source[start] != '\r') ++start;
                if (start == source.Length) return;
                if (source[start++] == '\r' && start < source.Length && source[start] == '\n') ++start;
            }
            int end = start;
            while (end < source.Length && source[end] != '\r' && source[end] != '\n') ++end;
            journalScriptSource.Focus();
            journalScriptSource.Select(start, end - start);
            // Logical source lines differ from visual lines once the pane wraps.
            if (!journalScriptSource.IsLoaded) return;
            int visual = journalScriptSource.GetLineIndexFromCharacterIndex(start);
            if (visual >= 0) journalScriptSource.ScrollToLine(visual);
        }

        private void ShowScriptError(InvalidDataException error)
        {
            ScriptMessage(error.Message, true);
            if (error.Data["ScriptLine"] is int line) SelectScriptLine(line);
        }

        private void LocateScriptRule()
        {
            int i = journalScriptPreview.SelectedIndex;
            if (i >= 0 && i < scriptPreviewLines.Length) SelectScriptLine(scriptPreviewLines[i]);
        }

        private void ScriptPreview_DoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (ItemsControl.ContainerFromElement(journalScriptPreview, e.OriginalSource as DependencyObject) is ListBoxItem)
                LocateScriptRule();
        }

        private void ScriptPreview_KeyDown(object sender, System.Windows.Input.KeyEventArgs e)
        {
            if (e.Key != System.Windows.Input.Key.Enter || journalScriptPreview.SelectedIndex < 0) return;
            e.Handled = true;
            LocateScriptRule();
        }

        private void PreviewScript()
        {
            journalScriptPreview.ItemsSource = null;
            journalScriptPreview.Visibility = Visibility.Collapsed;
            try
            {
                string source = journalScriptSource.Text;
                JournalScriptFile.ValidateSource(source);
                var rows = JournalScriptCompiler.CompilePlan(source, journalScriptAllowFix.IsChecked == true &&
                    journalScriptEnabled.IsChecked == true, out var policy);
                if (rows.Count == 0 && policy.Entries.Count == 0) throw new InvalidDataException("请至少写一条规则或投稿要求。");
                int total = rows.Count + (displayedJournal?.Rules.Count ?? 0);
                if (total > JournalStandards.RuleLimit)
                    throw new InvalidDataException($"含手工规则共 {total} 条，最多 {JournalStandards.RuleLimit} 条。");
                ShowScriptRows(rows, journalScriptEnabled.IsChecked == true ? "预览" : "停用预览", policy);
            }
            catch (InvalidDataException error) { ShowScriptError(error); }
        }

        private void ScriptPreview_Click(object sender, RoutedEventArgs e) => PreviewScript();

        private bool ReplaceScriptText(string text, bool example)
        {
            if (HasScriptDraft && !ConfirmJournal("替换当前未保存的脚本草稿？手工规则和版式不会改变。")) return false;
            SetScriptEditor(text, example && !string.IsNullOrWhiteSpace(text), false);
            PreviewScript();
            return true;
        }

        private void ScriptExample_Click(object sender, RoutedEventArgs e) =>
            ReplaceScriptText(JournalScriptCompiler.Example, true);

        internal bool OpenScriptFile(string path)
        {
            try
            {
                if (!ReplaceScriptText(JournalScriptFile.Read(path), false)) return false;
                ShowToast("已打开脚本草稿。请核对后启用，修复需另行授权。");
                return true;
            }
            catch (Exception error) { ScriptMessage("打开失败，原草稿已保留。" + error.Message, true); return false; }
        }

        private void ScriptOpen_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog { Filter = ScriptFilter, Title = "打开规则脚本", DefaultExt = ".mgs" };
            if (dialog.ShowDialog() == true) OpenScriptFile(dialog.FileName);
        }

        private void ScriptSaveAs_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new SaveFileDialog { Filter = ScriptFilter, Title = "另存规则脚本", FileName = "journal-rules.mgs",
                DefaultExt = ".mgs", AddExtension = true, OverwritePrompt = true };
            if (dialog.ShowDialog() != true) return;
            try
            {
                JournalScriptFile.Write(dialog.FileName, journalScriptSource.Text);
                ShowToast("已另存脚本源文。期刊设置未改变。");
            }
            catch (Exception error) { ScriptMessage("另存失败。" + error.Message, true); }
        }

        private void ScriptSave_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || displayedJournal == null || NamingJournal) return;
            string source = journalScriptSource.Text;
            if (source.Length > ScriptSourceLimit) { RefreshScriptOptions(false); return; }
            var settings = SettingsManager.CreateReadSnapshot();
            if (displayedJournal.Id != PickedJournal?.Id || JournalConflict(settings, checkScript: true))
            {
                ShowJournalConflict();
                ScriptMessage("期刊规范已更新。草稿未覆盖已保存的脚本，可先另存为文件。", true);
                return;
            }
            var journal = FindSelected(settings);
            journal.RuleScript = string.IsNullOrWhiteSpace(source) ? "" : source;
            journal.ScriptEnabled = journal.RuleScript.Length > 0 && journalScriptEnabled.IsChecked == true;
            journal.ScriptAllowFix = journal.ScriptEnabled && journalScriptAllowFix.IsChecked == true;
            try
            {
                JournalScriptFile.ValidateSource(journal.RuleScript);
                if (journal.ScriptEnabled) JournalStandards.Effective(journal);
            }
            catch (InvalidDataException error)
            {
                journalScriptPreview.ItemsSource = null;
                journalScriptPreview.Visibility = Visibility.Collapsed;
                ShowScriptError(error);
                return;
            }
            if (CommitJournal(settings, journal.Id, saved: SavedJournalPart.Script))
                ShowToast(journal.RuleScript.Length == 0 ? "已清除脚本，手工规则和版式仍保留。" :
                    !journal.ScriptEnabled ? "已保存并停用脚本。" :
                    IsPickedActive ? "脚本已保存，重新检查后生效。" : "脚本已保存，启用该期刊后生效。");
        }
    }
}

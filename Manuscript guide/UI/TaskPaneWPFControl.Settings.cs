using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        internal bool BusyForBackup => !IsIdle;

        private TimedBackupPlan shownPlan;

        private bool settingInterval;

        private void LoadTimedBackup()
        {
            try
            {
                var doc = host == null ? null : GetActiveDocument();
                RefreshTimedBackup(TimedBackupPlan.ForDocument(doc, TimelineDirectory));
            }
            catch (Exception ex)
            {
                RefreshTimedBackup(null);
                timedStatus.Text = "暂时无法读取本稿备份设置。";
                System.Diagnostics.Debug.WriteLine(ex);
            }
        }

        internal void RefreshTimedBackup(TimedBackupPlan plan)
        {
            if (panelRules.Visibility != Visibility.Visible) return;
            settingInterval = true;
            try
            {
                shownPlan = plan;
                pointHint.Text = PointSummary();
                if (timedInterval.ItemsSource == null)
                    timedInterval.ItemsSource = TimedBackupPlan.Intervals.Select(n => n == 0 ? "关闭" :
                        n == TimedBackupPlan.Smart ? "智能（5–30 分钟）" : $"每 {n} 分钟").ToArray();
                timedInterval.SelectedIndex = Array.IndexOf(TimedBackupPlan.Intervals, plan?.Minutes ?? 0);
                timedInterval.IsEnabled = plan != null && !plan.Running;
                retentionRow.Visibility = plan?.Enabled == true ? Visibility.Visible : Visibility.Collapsed;
                timedRetention.SelectedIndex = plan?.Tiered == true ? 1 : 0;
                timedRetention.IsEnabled = plan != null && !plan.Running;
                timedHint.Visibility = plan == null ? Visibility.Collapsed : Visibility.Visible;
                timedHint.Text = plan?.Enabled != true ? "选择间隔后立即生效，副本包含尚未保存的编辑。" :
                    plan.Tiered ? "近 1 小时每 5 分钟、近 24 小时每小时、近 30 天每天各留一份。固定项另外保留。" :
                    "保留最近 10 份通过校验的定时副本。固定项另外保留。";
                timedOrigin.Visibility = plan?.OriginalPath == null ? Visibility.Collapsed : Visibility.Visible;
                timedOrigin.Text = plan?.OriginalPath == null ? "" : "已关联原稿 · " + Path.GetFileName(plan.OriginalPath);
                timedOrigin.ToolTip = plan?.OriginalPath;
                RefreshBackupLocation(plan);
                timedStatus.Text = plan == null ? "定时备份仅适用于本地 DOCX。" :
                    !plan.Enabled ? "定时备份已关闭" :
                    plan.Running ? "正在备份…" :
                    (plan.Status == null ? "" : plan.Status + "\n") +
                    (plan.Adaptive ? $"当前 {plan.EffectiveMinutes} 分钟 · " : "") +
                    (plan.DueUtc <= DateTime.UtcNow ? "等待空闲时检查" : "下次检查 " + plan.DueUtc.ToLocalTime().ToString("HH:mm"));
            }
            finally { settingInterval = false; }
        }

        private void TimedInterval_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (settingInterval || timedInterval.SelectedIndex < 0 || shownPlan == null) return;
            try
            {
                var doc = GetActiveDocument();
                if (!ReferenceEquals(shownPlan, TimedBackupPlan.ForDocument(doc, TimelineDirectory))) return;
                int minutes = TimedBackupPlan.Intervals[timedInterval.SelectedIndex];
                if (minutes != 0 && (doc.ReadOnly || !new DocumentBackupService.WordSource(doc).CanExportDocx))
                    throw new IOException("请选择可编辑、无保护且不含宏或签名的普通本地 DOCX。");
                bool tiered = sender == timedRetention ? timedRetention.SelectedIndex == 1 :
                    minutes == TimedBackupPlan.Smart || shownPlan.Tiered;
                shownPlan.Configure(minutes, DateTime.UtcNow, tiered);
            }
            catch (Exception ex) { ShowNotice(ex.Message, "定时备份设置未生效", MessageBoxButton.OK, MessageBoxImage.Warning); }
            finally { LoadTimedBackup(); }
        }

        private void RefreshBackupLocation(TimedBackupPlan plan)
        {
            string home = null;
            string label = "保存稿件后可用";
            string tip = null;
            try
            {
                // Cloud manuscripts can have manual backups without a local timer.
                var folders = plan?.Folders ?? CurrentBackupFolders();
                if (folders != null)
                {
                    label = Path.GetFileName(folders.Home);
                    home = tip = folders.Home;
                }
            }
            catch (Exception ex)
            {
                label = "暂时无法确认位置";
                tip = ex.Message;
            }
            backupLocationName.Text = label;
            openBackupLocation.Tag = home;
            openBackupLocation.ToolTip = tip;
            openBackupLocation.IsEnabled = home != null;
        }

        private void OpenBackupLocation_Click(object sender, RoutedEventArgs e)
        {
            if (openBackupLocation.Tag is string home) OpenBackupDirectory(home);
        }

        internal void OnOpenSettingsRequested()
        {
            this.Dispatcher.Invoke(() =>
            {
                if (!IsIdle) return;
                Visibility = Visibility.Visible;
                ShowPanel("rules");
            });
        }

        private string scanSettingsHash;

        // A published reference identifies the form's base version. Clone the full model
        // only when committing, so opening the page never copies the journal library.
        private PluginSettings settingsDraft;

        private bool savingSettings, settingsConflict;

        private TextBox[] colorEditors;

        private TextBox[] ColorEditors => colorEditors ?? (colorEditors = new[]
        {
            txtColorPunc, txtColorCap, txtColorDash, txtColorData, txtColorItal, txtColorSub,
            txtColorWord, txtColorKeyword, txtColorCleanup, txtColorConsistency, txtColorCustom
        });

        private bool ConfirmDiscard(string question, string title)
        {
            if (notify != null) { notify(question); return false; }
            return MessageBox.Show(question, title, MessageBoxButton.YesNo, MessageBoxImage.Question,
                MessageBoxResult.No) == MessageBoxResult.Yes;
        }

        private void RefreshSettingsWarning()
        {
            var warning = SettingsManager.LoadWarning;
            homeWarning.Text = warning ?? "";
            homeWarning.Visibility = string.IsNullOrEmpty(warning) ? Visibility.Collapsed : Visibility.Visible;
            const string conflict = "设置已更新，当前草稿仍保留。请复制需要保留的内容，再点“重新加载”。";
            settingsWarning.Text = settingsConflict ? conflict + (string.IsNullOrEmpty(warning) ? "" : " " + warning) : warning ?? "";
            settingsWarning.Visibility = settingsWarning.Text.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        }

        private void OnSettingsChanged()
        {
            if (operations.IsClosed || Dispatcher.HasShutdownStarted) return;
            Dispatcher.Invoke(() =>
            {
                if (operations.IsClosed) return;
                var settings = SettingsManager.Current;
                CheckSubmissionPolicy(settings);
                string hash = DocumentStateManager.ComputeSettingsHash(settings);
                if (hash != scanSettingsHash)
                {
                    scanSettingsHash = hash;
                    operations.Cancel(true);
                    ProtectedRangeService.InvalidateCache();
                    DocumentStateManager.InvalidateAll();
                    if (selectionSession != null || currentSnapshot != null || displayedReview != null ||
                        currentIssues.Count > 0 || operations.Busy)
                        ClearCurrentDocumentView("检查规则已改变，请重新扫描。", false);
                }
                LoadReviewOptions(settings);
                RefreshScienceOptions();
                if (panelRepairs.Visibility == Visibility.Visible) RefreshRepairPage();
                RefreshSettingsWarning();
                RefreshJournalBadge();
                RefreshJournalFormats();
                if (panelJournal.Visibility == Visibility.Visible && !committingJournal) RefreshJournalPage();
                if (panelRules.Visibility == Visibility.Visible && !savingSettings) LoadSettingsToUI();
                if (!string.IsNullOrEmpty(currentModuleType)) PopulateModuleConfigPanel(currentModuleType);
            });
        }

        private void ReloadSettings_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            if (HasSettingsDraft && !ConfirmDiscard("重新加载会放弃尚未保存的高级设置，是否继续？", "重新加载设置")) return;
            ReloadSettings();
        }

        internal void ReloadSettings()
        {
            if (!IsIdle) return;
            SettingsManager.Load();
            settingsDraft = null;
            EventBus.TriggerSettingsChanged();
            LoadSettingsToUI();
            if (string.IsNullOrEmpty(SettingsManager.LoadWarning)) ShowToast("已重新加载设置。");
        }

        private bool HasSettingsDraft => settingsDraft != null && !SameSettingsFields(settingsDraft);

        // Compare only the fields owned by this page. Independent journal, format or
        // review changes can be retained without discarding an in-progress draft.
        private bool SameSettingsFields(PluginSettings baseline, PluginSettings other = null)
        {
            if (baseline.UseNativeSubscript != (other?.UseNativeSubscript ?? radUseNativeSubscript.IsChecked == true) ||
                baseline.OpenPaneOnStartup != (other?.OpenPaneOnStartup ?? chkOpenPaneOnStartup.IsChecked == true) ||
                baseline.WhitelistCasing != (other?.WhitelistCasing ?? txtWhitelistCasing.Text) ||
                baseline.WhitelistAcronyms != (other?.WhitelistAcronyms ?? txtWhitelistAcronyms.Text) ||
                baseline.CasingRatioThreshold != (other?.CasingRatioThreshold ?? (int)sldCasingRatio.Value) ||
                baseline.MaxAcronymLagCharacters.ToString() != (other?.MaxAcronymLagCharacters.ToString() ?? txtAcronymLag.Text))
                return false;
            foreach (var editor in ColorEditors)
            {
                string key = (string)editor.Tag;
                if (baseline.Colors[key] != (other == null ? editor.Text : other.Colors[key])) return false;
            }
            foreach (var box in ruleCheckBoxes)
            {
                var rule = (DiagnosticRuleDefinition)box.DataContext;
                if (GetRuleEnabled(baseline, rule) != (other == null ? box.IsChecked == true : GetRuleEnabled(other, rule)))
                    return false;
            }
            return true;
        }

        private void LoadSettingsToUI()
        {
            var settings = SettingsManager.Current;
            if (ReferenceEquals(settingsDraft, settings)) return;
            if (settingsDraft != null && HasSettingsDraft)
            {
                settingsConflict = !SameSettingsFields(settingsDraft, settings);
                if (!settingsConflict) settingsDraft = settings;
                RefreshSettingsWarning();
                return;
            }
            isLoadingSettings = true;
            try
            {
                settingsConflict = false;
                RefreshSettingsWarning();
                chkOpenPaneOnStartup.IsChecked = settings.OpenPaneOnStartup;
                txtWhitelistCasing.Text = settings.WhitelistCasing;
                txtWhitelistAcronyms.Text = settings.WhitelistAcronyms;
                sldCasingRatio.Value = settings.CasingRatioThreshold;
                txtCasingRatioVal.Text = settings.CasingRatioThreshold + "%";
                txtAcronymLag.Text = settings.MaxAcronymLagCharacters.ToString();
                foreach (var editor in ColorEditors)
                    if (settings.Colors.TryGetValue((string)editor.Tag, out string color)) editor.Text = color;
                RefreshKeywordColor();
                if (ruleCheckBoxes.Count == 0) BuildRuleTogglePanel(settings);
                else
                {
                    radUseNativeSubscript.IsChecked = settings.UseNativeSubscript;
                    radUseUnicodeSubscript.IsChecked = !settings.UseNativeSubscript;
                    foreach (var box in ruleCheckBoxes)
                        box.IsChecked = GetRuleEnabled(settings, (DiagnosticRuleDefinition)box.DataContext);
                }
                settingsDraft = settings;
            }
            finally { isLoadingSettings = false; }
        }

        private void AcronymLag_Changed(object sender, TextChangedEventArgs e)
        {
            if (acronymLagError != null && (isLoadingSettings || (int.TryParse(((TextBox)sender).Text, out int lag) && lag >= 0)))
                acronymLagError.Visibility = Visibility.Collapsed;
        }

        private void SaveSettings_Click(object sender, RoutedEventArgs e)
        {
            if (settingsDraft == null || !IsIdle) return;
            var settings = SettingsManager.CreateReadSnapshot();
            if (!ReferenceEquals(settingsDraft.Revision, settings.Revision) && !SameSettingsFields(settingsDraft, settings))
            {
                settingsConflict = true;
                RefreshSettingsWarning();
                settingsWarning.BringIntoView();
                return;
            }
            settings.UseNativeSubscript = radUseNativeSubscript.IsChecked == true;
            settings.OpenPaneOnStartup = chkOpenPaneOnStartup.IsChecked == true;
            settings.WhitelistCasing = txtWhitelistCasing.Text;
            settings.WhitelistAcronyms = txtWhitelistAcronyms.Text;
            settings.CasingRatioThreshold = (int)sldCasingRatio.Value;
            if (!int.TryParse(txtAcronymLag.Text, out int lag) || lag < 0)
            {
                acronymLagError.Visibility = Visibility.Visible;
                txtAcronymLag.Focus();
                txtAcronymLag.SelectAll();
                acronymLagError.BringIntoView();
                return;
            }
            settings.MaxAcronymLagCharacters = lag;

            foreach (var editor in ColorEditors)
                settings.Colors[(string)editor.Tag] = editor.Text;
            foreach (var box in ruleCheckBoxes)
                settings.EnabledRules[(string)box.Tag] = box.IsChecked == true;
            string beforeSaveHash = scanSettingsHash;
            savingSettings = true;
            try
            {
                if (!SettingsManager.TrySave(settings, out string saveError))
                {
                    settingsWarning.Text = "未能保存设置。" + saveError;
                    settingsWarning.Visibility = Visibility.Visible;
                    settingsWarning.BringIntoView();
                    return;
                }
                settingsDraft = SettingsManager.Current;
                settingsConflict = false;
                RefreshSettingsWarning();
            }
            finally { savingSettings = false; }
            ShowToast("设置已保存。");

            if (scanSettingsHash == beforeSaveHash)
            {
                ShowReviewPanel();
                return;
            }
            // Preserve the narrowest scope. A retired selection never becomes a full-document scan.
            if (!string.IsNullOrEmpty(currentModuleType))
            {
                if (currentModuleType == "all")
                {
                    OnFullScanRequested();
                }
                else if (ScienceRulesDisabled(currentModuleType))
                {
                    ShowPanel("science");
                    ShowToast(DiagnosticModuleRegistry.GetDisplayName(currentModuleType) + "规则已关闭，请先在「管理规则」中启用。");
                }
                else if (currentModuleType != "keyword" && currentModuleType != "rules")
                {
                    ShowPanel("active");
                    txtTitleText.Text = DiagnosticModuleRegistry.GetDisplayName(currentModuleType);
                    RunActiveScan(currentModuleType);
                }
                else
                {
                    ShowPanel("overview");
                }
            }
            else
            {
                ShowPanel("overview");
            }
        }

        private HashSet<Expander> expandedBeforeSearch;

        private static bool GetRuleEnabled(PluginSettings settings, DiagnosticRuleDefinition rule) =>
            settings.EnabledRules != null && settings.EnabledRules.TryGetValue(rule.Key, out bool enabled)
                ? enabled : rule.DefaultEnabled;
    }
}

using System;
using System.Globalization;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void UpdateProfileActions()
        {
            var selected = SelectedProfile;
            profilePlaceholder.Text = SaveToJournal ? "用途名，如正文、图注" : "个人方案名称";
            System.Windows.Automation.AutomationProperties.SetName(profileName, profilePlaceholder.Text);
            btnDeleteProfile.IsEnabled = selected != null && selected.Journal == SaveToJournal &&
                string.Equals(selected.Name, profileName.Text.Trim(), StringComparison.OrdinalIgnoreCase);
            btnDeleteProfile.ToolTip = SaveToJournal ? "删除当前期刊中选定的用途" : "删除选中的个人方案";
        }

        private bool LoadProfile()
        {
            var selected = SelectedProfile;
            InvalidateFormattingPreview();
            if (selected.Journal) profileDestination.SelectedIndex = 0;
            profileName.Text = selected.Name;
            UpdateProfileActions();
            try
            {
                settingPreset = true;
                foreach (var box in new[] { useLatin, useEastAsian, useSize, useSpacing, useBefore, useAfter,
                                            useIndent, useAlignment, useNext, useTogether, useWidow })
                    box.IsChecked = false;
                var journal = JournalStandards.Active(profileSource);
                var options = FormattingProfiles.Read(selected.Journal ? journal.Formats : profileSource.FormattingProfiles, selected.Name);
                int fields = PopulateFormatFields(options);
                string source = selected.Journal ? journal.Name + " · " : "";
                SetFormatMessage($"已载入“{source}{selected.Name}”的 {fields} 项设置。选中目标文字即可应用。");
                return true;
            }
            catch (Exception error) { SetFormatMessage(error.Message, true); return false; }
            finally { settingPreset = false; }
        }

        private bool ConfirmProfileAction(string message)
        {
            if (notify != null) { notify(message); return false; }
            return MessageBox.Show(message, "排版方案", MessageBoxButton.YesNo, MessageBoxImage.Question,
                MessageBoxResult.No) == MessageBoxResult.Yes;
        }

        private void SaveProfile_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            InvalidateFormattingPreview();
            try
            {
                VerifyProfileSource();
                string name = FormattingProfiles.Name(profileName.Text);
                var journal = SaveToJournal ? JournalStandards.Active(profileSource) : null;
                var profiles = journal?.Formats ?? profileSource.FormattingProfiles;
                // A temporary application scope must not silently drop saved settings.
                var options = ReadCheckedOptions(true, true);
                options.Validate();
                bool exists = profiles.ContainsKey(name);
                int version = formatSourceVersion;
                string target = journal == null ? "个人方案" : $"期刊“{journal.Name}”的用途";
                if (exists && !ConfirmProfileAction($"覆盖{target}“{name}”的排版设置吗？")) return;
                VerifyProfileSource(version);
                if (journal != null)
                {
                    if (!SettingsManager.TrySaveJournalFormat(journal.Id, name, options, exists, out var error))
                        throw new InvalidOperationException("未能保存期刊排版。" + error);
                }
                else
                {
                    var copy = FormattingProfiles.Copy(profiles);
                    FormattingProfiles.Save(copy, name, options, exists);
                    if (!SettingsManager.TrySaveFormattingProfiles(copy, out var error))
                        throw new InvalidOperationException("未能保存方案。" + error);
                }
                RefreshProfiles(name, journal != null);
                if (journal != null) OnJournalFormatsChanged();
                SetFormatMessage($"已将全部勾选项保存为{target}“{name}”。选中文字后可直接应用。");
            }
            catch (Exception error) { SetFormatMessage(error.Message, true); }
        }

        private void DeleteProfile_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || SelectedProfile == null || !btnDeleteProfile.IsEnabled) return;
            InvalidateFormattingPreview();
            try
            {
                VerifyProfileSource();
                string name = SelectedProfile.Name;
                var journal = SaveToJournal ? JournalStandards.Active(profileSource) : null;
                int version = formatSourceVersion;
                string target = journal == null ? "个人方案" : $"期刊“{journal.Name}”的用途";
                if (!ConfirmProfileAction($"删除{target}“{name}”吗？已排版的文字保持不变。")) return;
                VerifyProfileSource(version);
                if (journal != null)
                {
                    if (!SettingsManager.TryDeleteJournalFormat(journal.Id, name, out var error))
                        throw new InvalidOperationException("未能删除期刊排版。" + error);
                }
                else
                {
                    var copy = FormattingProfiles.Copy(profileSource.FormattingProfiles);
                    if (!copy.Remove(name)) throw new InvalidOperationException("该方案已不存在。");
                    if (!SettingsManager.TrySaveFormattingProfiles(copy, out var error))
                        throw new InvalidOperationException("未能删除方案。" + error);
                }
                RefreshProfiles();
                if (journal != null) OnJournalFormatsChanged();
                SetFormatMessage($"已删除{target}“{name}”。");
            }
            catch (Exception error) { SetFormatMessage(error.Message, true); }
        }

        private void ResetFormatting_Click(object sender, RoutedEventArgs e)
        {
            formatApplyScope.SelectedIndex = 0;
            SetPreset(0);
        }

        private void FormatPreset_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (settingPreset || btnFormatApply == null) return;
            if (SelectedProfile != null) LoadProfile();
            else if (formatPreset.SelectedItem is ComboBoxItem item) SetPreset(Array.IndexOf(builtInPresets, item));
        }

        private void SetPreset(int preset)
        {
            settingPreset = true;
            try
            {
                formatPreset.SelectedItem = builtInPresets[preset];
                btnDeleteProfile.IsEnabled = false;
                profileName.Clear();
                foreach (var box in new[] { useLatin, useEastAsian, useSize, useSpacing, useBefore, useAfter,
                                               useIndent, useAlignment, useNext, useTogether, useWidow }) box.IsChecked = false;
                ResetFontChoices();
                fmtSize.Text = "12";
                fmtSpacing.Text = "1.5";
                fmtBefore.Text = fmtAfter.Text = "0";
                fmtIndent.Text = "2";
                fmtAlignment.SelectedIndex = fmtNext.SelectedIndex = fmtTogether.SelectedIndex = fmtWidow.SelectedIndex = 0;
                switch (preset)
                {
                    case 1:
                        useLatin.IsChecked = useSize.IsChecked = useSpacing.IsChecked = useAfter.IsChecked = true;
                        fmtSpacing.Text = "2";
                        break;
                    case 2:
                        useEastAsian.IsChecked = useSize.IsChecked = useIndent.IsChecked = useSpacing.IsChecked = true;
                        useAlignment.IsChecked = true;
                        fmtAlignment.SelectedIndex = (int)SelectionAlignment.Justify;
                        break;
                    case 3:
                        useNext.IsChecked = useBefore.IsChecked = useAfter.IsChecked = useSize.IsChecked = true;
                        fmtBefore.Text = "12";
                        fmtAfter.Text = "6";
                        fmtSize.Text = "14";
                        break;
                    case 4:
                        useTogether.IsChecked = useSize.IsChecked = useSpacing.IsChecked = useAfter.IsChecked = true;
                        fmtSize.Text = "10.5";
                        fmtSpacing.Text = "1";
                        fmtAfter.Text = "6";
                        break;
                    case 5:
                        useBefore.IsChecked = useAfter.IsChecked = true;
                        break;
                }
            }
            finally { settingPreset = false; }
            InvalidateFormattingPreview();
            if ((useLatin.IsChecked == true && fmtLatin.SelectedIndex < 0) ||
                (useEastAsian.IsChecked == true && fmtEastAsian.SelectedIndex < 0))
                SetFormatMessage("本机未安装预设字体。请从列表选择其他字体，或取消勾选该项。", true);
        }

        private static string ReadFont(CheckBox check, ComboBox input)
        {
            if (check.IsChecked != true) return null;
            return input.SelectedItem as string ?? throw new InvalidOperationException($"请从本机字体列表选择“{check.Content}”。");
        }

        private static float? ReadFormatNumber(CheckBox check, ComboBox input)
        {
            if (check.IsChecked != true) return null;
            string value = input.Text.Trim();
            if (float.TryParse(value, NumberStyles.Float, CultureInfo.CurrentCulture, out float number) ||
                float.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number)) return number;
            throw new InvalidOperationException("请为“" + check.Content + "”填写数字。");
        }

        // Read only the active scope. An unfinished value in the other group
        // must neither block this preview nor be applied to the document.
        internal SelectionFormatOptions ReadFormatOptions()
        {
            switch (formatApplyScope.SelectedIndex)
            {
                case 0: return ReadCheckedOptions(true, true);
                case 1: return ReadCheckedOptions(true, false);
                case 2: return ReadCheckedOptions(false, true);
                default: throw new InvalidOperationException("请选择本次应用范围。");
            }
        }

        private SelectionFormatOptions ReadCheckedOptions(bool font, bool paragraph)
        {
            var options = new SelectionFormatOptions();
            if (font)
            {
                options.LatinFont = ReadFont(useLatin, fmtLatin);
                options.EastAsianFont = ReadFont(useEastAsian, fmtEastAsian);
                options.FontSize = ReadFormatNumber(useSize, fmtSize);
            }
            if (paragraph)
            {
                options.SpaceBefore = ReadFormatNumber(useBefore, fmtBefore);
                options.SpaceAfter = ReadFormatNumber(useAfter, fmtAfter);
                options.LineSpacing = ReadFormatNumber(useSpacing, fmtSpacing);
                options.FirstLineChars = ReadFormatNumber(useIndent, fmtIndent);
                if (useAlignment.IsChecked == true) options.Alignment = (SelectionAlignment)fmtAlignment.SelectedIndex;
                if (useNext.IsChecked == true) options.KeepWithNext = fmtNext.SelectedIndex == 0;
                if (useTogether.IsChecked == true) options.KeepTogether = fmtTogether.SelectedIndex == 0;
                if (useWidow.IsChecked == true) options.WidowControl = fmtWidow.SelectedIndex == 0;
            }
            return options;
        }

        private void FormatPreview_Click(object sender, RoutedEventArgs e) => RunUiAsync(() => RunFormattingAsync(false));

        private void FormatApply_Click(object sender, RoutedEventArgs e) => RunUiAsync(() => RunFormattingAsync(true));

        internal async Task RunFormattingAsync(bool apply)
        {
            if (!IsIdle) return;
            OperationCoordinator.Lease operation = null;
            var preview = formatPreview;
            var restoreFooter = CaptureReviewFooter();
            bool writing = false;
            InvalidateFormattingPreview();
            try
            {
                VerifyProfileSource();
                var options = ReadFormatOptions();
                if (formatApplyScope.SelectedIndex == 1 && !options.HasFont)
                    throw new InvalidOperationException("当前仅应用字体。请勾选字体或字号，或更改本次应用范围。");
                if (formatApplyScope.SelectedIndex == 2 && !options.HasParagraph)
                    throw new InvalidOperationException("当前仅应用段落和分页。请勾选相应设置，或更改本次应用范围。");
                options.Validate();
                var doc = GetActiveDocument();
                if (doc == null) throw new InvalidOperationException("请先打开文档，在正文中选中文字。");
                // Pin the selection before the first dispatcher yield. Direct
                // application performs the same inspection as a visible preview.
                var target = doc.Application.Selection.Range;
                int start = target.Start, end = target.End;
                var story = target.StoryType;
                int version = formatSourceVersion;
                operation = await BeginOperationAsync(doc, apply ? OperationKind.FormatApply : OperationKind.FormatPreview);
                activeFormatOperation = operation;
                txtFooterStatus.Text = apply ? "正在复核选区并应用格式…" : "正在检查选区及保护范围…";
                progressAudit.IsIndeterminate = true;
                await YieldToWordUiAsync(operation.Token);
                EnsureOperationDocumentIsActive(doc, operation.Token);
                VerifyProfileSource(version);
                var selected = doc.Application.Selection.Range;
                if (selected.StoryType != story || selected.Start != start || selected.End != end ||
                    (apply && preview != null && (preview.Start != start || preview.End != end)))
                    throw new InvalidOperationException("选区已变化，请确认要排版的文字后重试。");
                if (apply)
                {
                    if (preview == null)
                    {
                        preview = await SelectionFormatting.PreviewAsync(doc, options, operation.Token);
                        EnsureOperationDocumentIsActive(doc, operation.Token);
                        VerifyProfileSource(version);
                        if (!options.Matches(ReadFormatOptions()) || panelFormat.Visibility != Visibility.Visible)
                            throw new InvalidOperationException("排版选项已变化，请确认后再应用。");
                    }
                    txtFooterStatus.Text = "正在检查排版前恢复点…";
                    bool created = await CreateOperationPointAsync(doc, BackupOperation.Formatting, operation.Token);
                    EnsureOperationDocumentIsActive(doc, operation.Token);
                    VerifyProfileSource(version);
                    if (!options.Matches(ReadFormatOptions()) || panelFormat.Visibility != Visibility.Visible)
                        throw new InvalidOperationException("排版选项已变化，请重新预览。");
                    txtFooterStatus.Text = "正在复核选区并应用格式…";
                    try { await SelectionFormatting.ApplyAsync(doc, options, preview, operation.Token, () => writing = true); }
                    finally
                    {
                        // A COM error during formatting can leave a partially updated paragraph.
                        // Never let previous diagnostic positions authorize another write.
                        if (writing && displayedReview != null) ClearCurrentDocumentView("请重新扫描以核对排版。", false);
                    }
                    if (!operation.CanReport) return;
                    SetFormatMessage("已应用选区排版。按 Ctrl+Z 可一次撤销。" +
                        (created ? "已保留排版前恢复点。" : "本次未创建恢复点。"));
                }
                else
                {
                    var result = await SelectionFormatting.PreviewAsync(doc, options, operation.Token);
                    EnsureOperationDocumentIsActive(doc, operation.Token);
                    VerifyProfileSource(version);
                    if (!options.Matches(ReadFormatOptions()) || panelFormat.Visibility != Visibility.Visible)
                        throw new InvalidOperationException("排版选项已变化，请重新预览。");
                    formatPreview = result;
                    SetFormatMessage(result.Summary);
                    btnFormatApply.IsEnabled = true;
                }
            }
            catch (OperationCanceledException) { if (operation?.CanReport == true) SetFormatMessage("操作已取消，请重新选择文字。"); }
            catch (Exception error) { if (operation?.CanReport != false) SetFormatMessage(error.Message, true); }
            finally
            {
                if (ReferenceEquals(activeFormatOperation, operation)) activeFormatOperation = null;
                bool restore = !writing && operation?.CanReport == true;
                EndOperation(operation);
                if (restore) restoreFooter();
            }
        }
    }
}

using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private SelectionFormatPreview formatPreview;
        private bool settingPreset;
        private sealed class FormatProfile
        {
            internal string Name;
            internal bool Journal;
        }

        private ComboBoxItem[] builtInPresets;
        private string[] builtInPresetNames;
        private int formatSourceVersion;
        private OperationCoordinator.Lease activeFormatOperation;
        private string formatJournalId;
        private bool SaveToJournal => formatJournalId != null && profileDestination.SelectedIndex == 0;
        private PluginSettings profileSource;
        private FormatProfile SelectedProfile => (formatPreset.SelectedItem as ComboBoxItem)?.Tag as FormatProfile;
        private const string PreviewHint = "选择或输入格式会自动勾选该项。取消勾选可保留原格式。";

        private void ResetFontChoices()
        {
            if (fmtLatin.ItemsSource == null)
                fmtLatin.ItemsSource = fmtEastAsian.ItemsSource = LocalFontFamilies.Current.Names;
            fmtLatin.SelectedItem = LocalFontFamilies.Current.Resolve("Times New Roman");
            fmtEastAsian.SelectedItem = LocalFontFamilies.Current.Resolve("宋体");
        }

        private void EnsureFontChoices()
        {
            if (fmtLatin.ItemsSource != null) return;
            bool previous = settingPreset;
            settingPreset = true;
            try { ResetFontChoices(); }
            finally { settingPreset = previous; }
        }

        private void InitializeFormatting(bool loadFonts)
        {
            if (loadFonts) EnsureFontChoices();
            builtInPresets = formatPreset.Items.Cast<ComboBoxItem>().ToArray();
            builtInPresetNames = builtInPresets.Select(item => (string)item.Content).ToArray();
            profileName.TextChanged += (sender, args) => UpdateProfileActions();
            profileDestination.SelectionChanged += (sender, args) => UpdateProfileActions();
            formatApplyScope.SelectionChanged += (sender, args) => InvalidateFormattingPreview();
            panelFormat.IsVisibleChanged += (sender, args) =>
            {
                if (panelFormat.IsVisible && FormatSourcesChanged()) RefreshProfiles();
            };
            RefreshProfiles();
            BindFormatField(useLatin, fmtLatin);
            BindFormatField(useEastAsian, fmtEastAsian);
            BindFormatField(useSize, fmtSize);
            BindFormatField(useAlignment, fmtAlignment);
            BindFormatField(useSpacing, fmtSpacing);
            BindFormatField(useBefore, fmtBefore);
            BindFormatField(useAfter, fmtAfter);
            BindFormatField(useIndent, fmtIndent);
            BindFormatField(useNext, fmtNext);
            BindFormatField(useTogether, fmtTogether);
            BindFormatField(useWidow, fmtWidow);
        }

        private void BindFormatField(CheckBox check, ComboBox input)
        {
            check.Checked += (sender, args) => FormatFieldChanged(null);
            check.Unchecked += (sender, args) => FormatFieldChanged(null);
            // Custom numeric values have no selected item in the list.
            input.SelectionChanged += (sender, args) =>
                FormatFieldChanged(input.IsEditable || input.SelectedIndex >= 0 ? check : null);
            if (input.IsEditable)
                input.AddHandler(TextBoxBase.TextChangedEvent, new TextChangedEventHandler((sender, args) =>
                {
                    // An editable ComboBox also updates its text when WPF creates its template.
                    if (args.OriginalSource is TextBox editor && editor.IsKeyboardFocusWithin)
                        FormatFieldChanged(check);
                }), true);

            // Choosing the displayed default again does not raise SelectionChanged.
            // Opening the list, tabbing through it or pressing Escape must remain passive.
            input.PreviewKeyDown += (sender, args) =>
            {
                if (args.Key == Key.Enter && !args.IsRepeat && !settingPreset &&
                    (input.SelectedIndex >= 0 || (input.IsEditable && !string.IsNullOrWhiteSpace(input.Text))))
                    check.IsChecked = true;
            };
            input.PreviewMouseUp += (sender, args) =>
            {
                if (args.ChangedButton == MouseButton.Left && input.IsDropDownOpen && !settingPreset &&
                    args.OriginalSource is DependencyObject source &&
                    ItemsControl.ContainerFromElement(input, source) is ComboBoxItem item && item.IsSelected)
                    check.IsChecked = true;
            };
        }

        private void FormatFieldChanged(CheckBox edited)
        {
            if (settingPreset) return;
            settingPreset = true;
            try
            {
                if (edited != null) edited.IsChecked = true;
                formatPreset.SelectedIndex = 0;
                btnDeleteProfile.IsEnabled = false;
            }
            finally { settingPreset = false; }
            InvalidateFormattingPreview();
        }

        internal bool HasFormattingPreview => formatPreview != null;

        private void UpdateFormatAction()
        {
            bool font = useLatin.IsChecked == true || useEastAsian.IsChecked == true || useSize.IsChecked == true;
            bool paragraph = useAlignment.IsChecked == true || useSpacing.IsChecked == true || useBefore.IsChecked == true ||
                useAfter.IsChecked == true || useIndent.IsChecked == true || useNext.IsChecked == true ||
                useTogether.IsChecked == true || useWidow.IsChecked == true;
            int scope = formatApplyScope.SelectedIndex;
            bool applicable = (font && scope != 2) || (paragraph && scope != 1);
            btnFormatApply.IsEnabled = btnFormatPreview.IsEnabled = applicable;
            if (!font && !paragraph) SetFormatMessage(PreviewHint);
            else if (!applicable)
                SetFormatMessage("勾选项不在本次应用范围内。请更改上方范围或选择相应的格式。");
            else if (font && scope == 2)
                SetFormatMessage("本次只调整段落和分页。要同时应用字体，请选择“全部勾选项”。");
            else if (paragraph && scope == 1)
                SetFormatMessage("本次只调整字体。要同时调整段落和分页，请选择“全部勾选项”。");
            else SetFormatMessage("可直接应用勾选项，也可先预览。按 Ctrl+Z 可一次撤销。");
        }

        private void InvalidateFormattingPreview()
        {
            // The final protected-range inspection also yields to the UI. Edits there
            // must cancel the pending write even after the backup has completed.
            activeFormatOperation?.Cancel();
            formatPreview = null;
            UpdateFormatAction();
        }

        private void SetFormatMessage(string text, bool error = false)
        {
            formatMessage.Text = text;
            formatMessage.SetResourceReference(TextBlock.ForegroundProperty, error ? "PaneWarning" : "PaneSecondary");
            formatMessageHost.ScrollToTop();
        }

        private void SampleSelection_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle) return;
            InvalidateFormattingPreview();
            try
            {
                var sample = SelectionFormatSampler.Read(GetActiveDocument());
                if (!sample.HasFont && !sample.HasParagraph)
                    throw new InvalidOperationException("选区没有可复用的一致格式，请选取同一段中的文字。");
                SetPreset(0);
                int fields = PopulateFormatFields(sample);
                SetFormatMessage($"已读取 {fields} 项一致格式，已跳过混合或不支持的项目。选中目标文字即可应用。");
            }
            catch (Exception error) { SetFormatMessage(error.Message, true); }
            finally { settingPreset = false; }
        }

        private int PopulateFormatFields(SelectionFormatOptions sample)
        {
            settingPreset = true;
            try
            {
                int fields = 0;
                void Populate(CheckBox box, ComboBox input, string text)
                {
                    if (text == null) return;
                    if (input == fmtLatin || input == fmtEastAsian)
                    {
                        input.SelectedItem = LocalFontFamilies.Current.Resolve(text);
                        if (input.SelectedIndex < 0) return;
                    }
                    else input.Text = text;
                    box.IsChecked = true;
                    fields++;
                }
                void Select(CheckBox box, ComboBox input, int index)
                {
                    if (index < 0) return;
                    input.SelectedIndex = index;
                    box.IsChecked = true;
                    fields++;
                }
                string Number(float? value) => value?.ToString("0.##", CultureInfo.InvariantCulture);
                int Flag(bool? value) => !value.HasValue ? -1 : value.Value ? 0 : 1;
                Populate(useLatin, fmtLatin, sample.LatinFont);
                Populate(useEastAsian, fmtEastAsian, sample.EastAsianFont);
                Populate(useSize, fmtSize, Number(sample.FontSize));
                Populate(useSpacing, fmtSpacing, Number(sample.LineSpacing));
                Populate(useBefore, fmtBefore, Number(sample.SpaceBefore));
                Populate(useAfter, fmtAfter, Number(sample.SpaceAfter));
                Populate(useIndent, fmtIndent, Number(sample.FirstLineChars));
                Select(useAlignment, fmtAlignment, sample.Alignment.HasValue ? (int)sample.Alignment.Value : -1);
                Select(useNext, fmtNext, Flag(sample.KeepWithNext));
                Select(useTogether, fmtTogether, Flag(sample.KeepTogether));
                Select(useWidow, fmtWidow, Flag(sample.WidowControl));
                UpdateFormatAction();
                return fields;
            }
            finally { settingPreset = false; }
        }

        private void FormatPreset_Opened(object sender, EventArgs e)
        {
            if (FormatSourcesChanged()) RefreshProfiles();
        }

        private bool FormatSourcesChanged()
        {
            var settings = SettingsManager.Current;
            return !ReferenceEquals(profileSource, settings) || formatJournalId != JournalStandards.Active(settings)?.Id;
        }

        internal void RefreshJournalFormats()
        {
            if (builtInPresets != null) RefreshProfiles();
        }

        partial void OnJournalFormatsChanged();

        internal void BeginJournalFormat()
        {
            if (!IsIdle || builtInPresets == null) return;
            InvalidateFormattingPreview();
            if (FormatSourcesChanged()) RefreshProfiles();
            if (formatJournalId == null) return;
            ShowPanel("format");
            formatScroll.ScrollToTop();
            formatApplyScope.SelectedIndex = 0;
            // Reuse any sampled or loaded fields, but never target an existing name by default.
            settingPreset = true;
            try
            {
                formatPreset.SelectedItem = builtInPresets[0];
                profileDestination.SelectedIndex = 0;
                profileName.Clear();
                UpdateProfileActions();
            }
            finally { settingPreset = false; }
            profileName.Focus();
            SetFormatMessage("可从选区取样或选择已有方案，填写用途名后保存到期刊。");
        }

        internal bool OpenJournalFormat(string name)
        {
            if (!IsIdle || builtInPresets == null) return false;
            InvalidateFormattingPreview();
            var journal = JournalStandards.Active(SettingsManager.Current);
            if (journal == null || string.IsNullOrWhiteSpace(name) || !journal.Formats.ContainsKey(name)) return false;
            ShowPanel("format");
            formatScroll.ScrollToTop();
            formatApplyScope.SelectedIndex = 0;
            return RefreshProfiles(name, true);
        }

        private bool RefreshProfiles(string select = null, bool journalProfile = false)
        {
            // A queued Word preview can outlive a settings refresh.
            formatSourceVersion++;
            InvalidateFormattingPreview();
            profileSource = SettingsManager.Current;
            var journal = JournalStandards.Active(profileSource);
            bool reset = SelectedProfile != null;
            var selected = reset ? builtInPresets[0] : formatPreset.SelectedItem as ComboBoxItem;
            settingPreset = true;
            try
            {
                if (formatJournalId != journal?.Id) profileDestination.SelectedIndex = 0;
                formatJournalId = journal?.Id;
                profileTargetRow.Visibility = journal == null ? Visibility.Collapsed : Visibility.Visible;
                formatJournalName.Text = journal == null ? "" : "期刊 · " + journal.Name;
                formatJournalName.ToolTip = journal?.Name;
                UpdateProfileActions();

                void AddProfile(string name, bool fromJournal)
                {
                    var item = new ComboBoxItem
                    {
                        Tag = new FormatProfile { Name = name, Journal = fromJournal },
                        Content = (fromJournal ? "期刊 · " : "个人 · ") + name,
                        ToolTip = (fromJournal ? journal.Name : "个人方案") + " · " + name
                    };
                    formatPreset.Items.Add(item);
                    if (journalProfile == fromJournal && string.Equals(select, name, StringComparison.OrdinalIgnoreCase))
                        selected = item;
                }

                formatPreset.Items.Clear();
                formatPreset.Items.Add(builtInPresets[0]);
                if (journal != null)
                    foreach (string name in journal.Formats.Keys.OrderBy(v => v, StringComparer.CurrentCultureIgnoreCase))
                        AddProfile(name, true);
                for (int index = 1; index < builtInPresets.Length; index++)
                {
                    var item = builtInPresets[index];
                    item.Content = (journal == null ? "" : "内置 · ") + builtInPresetNames[index];
                    formatPreset.Items.Add(item);
                }
                foreach (string name in profileSource.FormattingProfiles.Keys.OrderBy(v => v, StringComparer.CurrentCultureIgnoreCase))
                    AddProfile(name, false);
                formatPreset.SelectedItem = selected ?? builtInPresets[0];
            }
            finally { settingPreset = false; }
            if (SelectedProfile != null) return LoadProfile();
            if (reset) SetPreset(0);
            return false;
        }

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

        private void VerifyProfileSource(int? expectedVersion = null)
        {
            if ((!expectedVersion.HasValue || expectedVersion.Value == formatSourceVersion) && !FormatSourcesChanged()) return;
            RefreshProfiles();
            throw new InvalidOperationException("期刊或排版方案已变化，请核对后重试。");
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

using System;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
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

        private void VerifyProfileSource(int? expectedVersion = null)
        {
            if ((!expectedVersion.HasValue || expectedVersion.Value == formatSourceVersion) && !FormatSourcesChanged()) return;
            RefreshProfiles();
            throw new InvalidOperationException("期刊或排版方案已变化，请核对后重试。");
        }
    }
}

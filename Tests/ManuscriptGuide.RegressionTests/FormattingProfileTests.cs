using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunFormattingProfileTests()
        {
            Run("Selecting any format activates just that field and preserves manual exclusions", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var pane = new TaskPaneWPFControl(null, _ => { });
                    try
                    {
                        pane.RunReviewCommandAsync(ReviewCommand.Formatting).GetAwaiter().GetResult();
                        pane.Measure(new Size(300, 640));
                        pane.Arrange(new Rect(0, 0, 300, 640));
                        pane.UpdateLayout();
                        var fields = new[] { "Latin", "EastAsian", "Size", "Alignment", "Spacing", "Before",
                            "After", "Indent", "Next", "Together", "Widow" };
                        var apply = (Button)pane.FindName("btnFormatApply");
                        var preview = (Button)pane.FindName("btnFormatPreview");
                        var presets = (ComboBox)pane.FindName("formatPreset");
                        var scope = (ComboBox)pane.FindName("formatApplyScope");
                        ComboBox Input(string field) => (ComboBox)pane.FindName("fmt" + field);
                        CheckBox Check(string field) => (CheckBox)pane.FindName("use" + field);
                        void AssertOnly(string included)
                        {
                            foreach (string field in fields)
                                AssertTrue(Input(field).IsEnabled && Input(field).Focusable &&
                                    (Check(field).IsChecked == true) == (included == field), "unexpected field: " + field);
                            AssertTrue(apply.IsEnabled == (included != null) && preview.IsEnabled == apply.IsEnabled &&
                                !pane.HasFormattingPreview, "action state: " + included);
                        }
                        AssertOnly(null);
                        foreach (string field in fields)
                        {
                            var input = Input(field);
                            input.SelectedIndex = input.SelectedIndex == 0 ? 1 : 0;
                            AssertOnly(field);
                            var options = pane.ReadFormatOptions();
                            options.Validate();
                            Check(field).IsChecked = false;
                            AssertOnly(null);
                            AssertTrue(pane.ReadFormatOptions().Matches(new SelectionFormatOptions()), "unchecked field leaked");
                        }
                        Input("Size").Text = "13.5";
                        AssertOnly("Size");
                        AssertTrue(pane.ReadFormatOptions().FontSize == 13.5f, "custom size ignored");
                        scope.SelectedIndex = 2;
                        AssertTrue(!apply.IsEnabled && !preview.IsEnabled && Check("Size").IsChecked == true,
                            "font-only change escaped the paragraph scope");
                        scope.SelectedIndex = 0;
                        AssertOnly("Size");
                        presets.SelectedIndex = 5;
                        AssertTrue(pane.ReadFormatOptions().Matches(new SelectionFormatOptions { SpaceBefore = 0, SpaceAfter = 0 }),
                            "preset changes enabled unrelated fields");
                        presets.SelectedIndex = 0;
                        pane.UpdateLayout();
                        AssertOnly(null);
                    }
                    finally { pane.Shutdown(); }
                }
            });
            Run("Keyboard confirmation enables an unchanged default while Escape and Tab leave it excluded", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                using (var source = new HwndSource(new HwndSourceParameters("Format keys") { WindowStyle = 0 }))
                {
                    var pane = new TaskPaneWPFControl(null, _ => { });
                    try
                    {
                        pane.RunReviewCommandAsync(ReviewCommand.Formatting).GetAwaiter().GetResult();
                        var alignment = (ComboBox)pane.FindName("fmtAlignment");
                        var check = (CheckBox)pane.FindName("useAlignment");
                        void Press(Key key) => alignment.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, key)
                            { RoutedEvent = Keyboard.PreviewKeyDownEvent });
                        Press(System.Windows.Input.Key.Tab);
                        Press(System.Windows.Input.Key.Escape);
                        AssertTrue(check.IsChecked == false && !pane.ReadFormatOptions().HasParagraph, "navigation applied a default");
                        Press(System.Windows.Input.Key.Enter);
                        AssertTrue(check.IsChecked == true && pane.ReadFormatOptions().Matches(
                            new SelectionFormatOptions { Alignment = SelectionAlignment.Left }), "Enter lost the displayed value");
                        check.IsChecked = false;
                        Press(System.Windows.Input.Key.Tab);
                        AssertTrue(!pane.ReadFormatOptions().HasParagraph, "Tab re-enabled an excluded field");
                    }
                    finally { pane.Shutdown(); }
                }
            });
            RunBackupTest("Personal presets keep only checked fields, persist and survive partial imports", root =>
            {
                var settings = new PluginSettings { OpenPaneOnStartup = false };
                var options = new SelectionFormatOptions
                {
                    FontSize = 10.5f, KeepTogether = false, SpaceBefore = 0, WidowControl = false,
                    Alignment = SelectionAlignment.Center, LineSpacing = 1.15f
                };
                var profiles = settings.FormattingProfiles;
                FormattingProfiles.Save(profiles, " 图注 A ", options, false);
                CheckBackup(profiles["图注 a"].Count == 6 && !profiles["图注 A"].ContainsKey("SpaceAfter"),
                    "unchecked fields were saved");
                string path = Path.Combine(root, "profile.json");
                SettingsManager.WriteSettings(path, settings);
                var saved = SettingsManager.ParseSettings(File.ReadAllText(path), new PluginSettings());
                CheckBackup(FormattingProfiles.Read(saved.FormattingProfiles, "图注 a").Matches(options),
                    "profile round trip lost unchecked, zero, false or alignment");
                var legacy = SettingsManager.ParseSettings("{\"EnabledRules\":{\"global.auto_backup_before_bulk_fix\":false}}", saved);
                FormattingProfiles.Save(legacy.FormattingProfiles, "图注 A", new SelectionFormatOptions { SpaceAfter = 8 }, true);
                CheckBackup(FormattingProfiles.Read(saved.FormattingProfiles, "图注 A").Matches(options) &&
                    legacy.FormattingProfiles.Count == 1 && legacy.FormattingProfiles["图注 A"].Count == 1 &&
                    legacy.FormattingProfiles.Remove("图注 a") && saved.FormattingProfiles.Count == 1, "profiles are aliased");
                return Task.CompletedTask;
            });
            Run("Profile validation rejects duplicates, missing fonts and malformed imported data", () =>
            {
                var settings = new PluginSettings();
                var options = new SelectionFormatOptions { KeepTogether = true };
                FormattingProfiles.Save(settings.FormattingProfiles, "test", options, false);
                Action[] invalid =
                {
                    () => FormattingProfiles.Name("   "),
                    () => FormattingProfiles.Name("__type"),
                    () => FormattingProfiles.Save(settings.FormattingProfiles, "TEST", options, false),
                    () => SettingsManager.ParseSettings("{\"FormattingProfiles\":{\"bad\":{\"SpaceAfter\":-1}}}", settings),
                    () => SettingsManager.ParseSettings("{\"FormattingProfiles\":{\"bad\":{\"KeepWithNext\":0}}}", settings),
                    () => SettingsManager.ParseSettings("{\"FormattingProfiles\":{\"bad\":{\"Unknown\":true}}}", settings),
                    () => SettingsManager.ParseSettings("{\"FormattingProfiles\":{\"bad\":{\"LatinFont\":\"ManuGuide__no_font\"}}}", settings),
                    () => SettingsManager.ParseSettings("{\"FormattingProfiles\":{\"bad\":{}}}", settings)
                };
                foreach (var action in invalid)
                {
                    try { action(); }
                    catch (InvalidDataException) { continue; }
                    catch (InvalidOperationException) { continue; }
                    throw new InvalidOperationException("invalid profile accepted");
                }
                AssertTrue(settings.FormattingProfiles.Count == 1, "rejected import changed the user profile");
            });
            Run("Journal formats remain separate from identically named personal profiles and built-in presets", () =>
            {
                var settings = new PluginSettings();
                var journal = new JournalStandard { Name = "Journal of Experimental Materials and Applied Physics" };
                var second = new JournalStandard { Name = "第二刊" };
                settings.JournalStandards.Add(journal);
                settings.JournalStandards.Add(second);
                settings.ActiveJournalId = journal.Id;
                var body = new SelectionFormatOptions { FontSize = 11, WidowControl = false };
                var personal = new SelectionFormatOptions { SpaceAfter = 6 };
                FormattingProfiles.Save(journal.Formats, "正文", body, false);
                FormattingProfiles.Save(second.Formats, "正文", new SelectionFormatOptions { SpaceBefore = 12 }, false);
                FormattingProfiles.Save(settings.FormattingProfiles, "正文", personal, false);
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var prompts = new List<string>();
                    var pane = new TaskPaneWPFControl(null, prompts.Add);
                    try
                    {
                        var presets = (ComboBox)pane.FindName("formatPreset");
                        var target = (ComboBox)pane.FindName("profileDestination");
                        var scope = (ComboBox)pane.FindName("formatApplyScope");
                        var apply = (Button)pane.FindName("btnFormatApply");
                        var save = (Button)pane.FindName("btnSaveProfile");
                        var delete = (Button)pane.FindName("btnDeleteProfile");
                        var name = (TextBox)pane.FindName("profileName");
                        var label = (TextBlock)pane.FindName("formatJournalName");
                        scope.SelectedIndex = 1;
                        AssertTrue(pane.OpenJournalFormat("正文") && presets.SelectedIndex == 1 && target.SelectedIndex == 0 &&
                            scope.SelectedIndex == 0 && pane.ReadFormatOptions().Matches(body) && apply.IsEnabled && !pane.HasFormattingPreview &&
                            label.Text.Contains(journal.Name) && delete.IsEnabled, "journal use was not opened safely");
                        pane.Measure(new Size(280, 640));
                        pane.Arrange(new Rect(0, 0, 280, 640));
                        pane.UpdateLayout();
                        AssertTrue(label.ActualWidth > 50 && name.ActualWidth > 75 &&
                            target.TranslatePoint(new Point(target.ActualWidth, 0), pane).X <= 280,
                            "long journal name displaced the destination or name field");
                        save.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        delete.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        AssertTrue(prompts.Count == 2 && prompts[0].Contains(journal.Name) && prompts[1].Contains(journal.Name) &&
                            prompts[1].Contains("删除"), "journal edit confirmations lacked the journal identity");
                        target.SelectedIndex = 1;
                        AssertTrue(!delete.IsEnabled && pane.ReadFormatOptions().Matches(body), "destination changed the loaded fields");
                        save.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        AssertTrue(prompts.Count == 3 && prompts[2].Contains("个人方案"), "personal overwrite used the wrong store");
                        presets.SelectedIndex = presets.Items.Count - 1;
                        AssertTrue(delete.IsEnabled && pane.ReadFormatOptions().Matches(personal), "personal fields were shadowed");
                        target.SelectedIndex = 0;
                        save.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        AssertTrue(!delete.IsEnabled && prompts.Count == 4 && prompts[3].Contains(journal.Name) &&
                            pane.ReadFormatOptions().Matches(personal), "personal-to-journal copy targeted the wrong profile");
                        target.SelectedIndex = 1;
                        pane.BeginJournalFormat();
                        AssertTrue(!pane.HasFormattingPreview && !delete.IsEnabled && name.Text == "" && target.SelectedIndex == 0 &&
                            presets.SelectedIndex == 0 && pane.ReadFormatOptions().Matches(personal) &&
                            FormattingProfiles.Read(settings.FormattingProfiles, "正文").Matches(personal),
                            "new journal use lost existing fields or targeted a personal profile");
                        presets.SelectedIndex = 2;
                        AssertTrue(pane.ReadFormatOptions().LineSpacing == 2, "journal options shifted the built-in mappings");
                        presets.SelectedIndex = 1;
                        name.Text = "图注";
                        AssertTrue(!delete.IsEnabled, "renamed field could delete the original profile");
                        settings.ActiveJournalId = second.Id;
                        pane.RefreshJournalFormats();
                        AssertTrue(!pane.HasFormattingPreview && !delete.IsEnabled && presets.SelectedIndex == 0 &&
                            pane.OpenJournalFormat("正文") && pane.ReadFormatOptions().SpaceBefore == 12,
                            "journal change retained the old preview or profile");
                        settings.ActiveJournalId = "";
                        pane.RefreshJournalFormats();
                        presets.SelectedIndex = 1;
                        AssertTrue(!pane.OpenJournalFormat("正文") && pane.ReadFormatOptions().LineSpacing == 2 &&
                            ((DockPanel)pane.FindName("profileTargetRow")).Visibility == Visibility.Collapsed &&
                            FormattingProfiles.Read(journal.Formats, "正文").Matches(body) &&
                            FormattingProfiles.Read(settings.FormattingProfiles, "正文").Matches(personal),
                            "disabling journals disturbed personal profiles or built-in indices");
                    }
                    finally { pane.Shutdown(); }
                }
            });
            Run("Narrow pane restores selected fields, disarms preview and confirms profile edits", () =>
            {
                var settings = new PluginSettings();
                var options = new SelectionFormatOptions { KeepWithNext = false, SpaceBefore = 0, FontSize = 12, WidowControl = true };
                FormattingProfiles.Save(settings.FormattingProfiles, "图注", options, false);
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var prompts = new List<string>();
                    var pane = new TaskPaneWPFControl(null, prompts.Add);
                    try
                    {
                        EventBus.TriggerReview(ReviewCommand.OpenManuscript);
                        var presets = (ComboBox)pane.FindName("formatPreset");
                        var apply = (Button)pane.FindName("btnFormatApply");
                        presets.SelectedIndex = 1;
                        presets.SelectedIndex = presets.Items.Count - 1;
                        AssertTrue(!pane.HasFormattingPreview && apply.IsEnabled && pane.ReadFormatOptions().Matches(options), "profile retained prior fields");
                        pane.Measure(new Size(280, 720));
                        pane.Arrange(new Rect(0, 0, 280, 720));
                        pane.UpdateLayout();
                        var scope = (ComboBox)pane.FindName("formatApplyScope");
                        var widow = (ComboBox)pane.FindName("fmtWidow");
                        int selectedProfile = presets.SelectedIndex;
                        scope.SelectedIndex = 1;
                        var fontOnly = pane.ReadFormatOptions();
                        AssertTrue(!pane.HasFormattingPreview && fontOnly.FontSize == 12 && !fontOnly.HasParagraph &&
                            ((CheckBox)pane.FindName("useWidow")).IsChecked == true, "font scope cleared paragraph options");
                        scope.SelectedIndex = 2;
                        var paragraphs = pane.ReadFormatOptions();
                        AssertTrue(!paragraphs.HasFont && paragraphs.KeepWithNext == false &&
                            paragraphs.WidowControl == true && paragraphs.SpaceBefore == 0, "paragraph scope changed fields");
                        scope.SelectedIndex = 0;
                        AssertTrue(presets.SelectedIndex == selectedProfile && pane.ReadFormatOptions().Matches(options),
                            "changing application scope lost the selected profile");
                        AssertTrue(scope.ActualWidth >= 140 && scope.TranslatePoint(new Point(scope.ActualWidth, 0), pane).X <= 280 &&
                            widow.ActualWidth >= 72 && widow.TranslatePoint(new Point(widow.ActualWidth, 0), pane).X <= 280,
                            "narrow scope or widow control clipped");
                        var delete = (Button)pane.FindName("btnDeleteProfile");
                        var name = (TextBox)pane.FindName("profileName");
                        AssertTrue(delete.IsEnabled && name.Text == "图注" && name.ActualWidth > 70 &&
                            delete.TranslatePoint(new Point(delete.ActualWidth, 0), pane).X <= 280, "narrow profile row");
                        ((Button)pane.FindName("btnSaveProfile")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        delete.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        AssertTrue(prompts.Count == 2 && prompts[0].Contains("覆盖") && prompts[1].Contains("删除") &&
                            settings.FormattingProfiles.Count == 1 && pane.ReadFormatOptions().Matches(options),
                            "cancelled profile editing was not isolated");
                        scope.SelectedIndex = 2;
                        ((ComboBox)pane.FindName("fmtSize")).Text = "unfinished";
                        AssertTrue(pane.ReadFormatOptions().WidowControl == true, "inactive font input blocked paragraph scope");
                        scope.SelectedIndex = 1;
                        ((ComboBox)pane.FindName("fmtSize")).Text = "11";
                        ((ComboBox)pane.FindName("fmtBefore")).Text = "unfinished";
                        AssertTrue(pane.ReadFormatOptions().FontSize == 11, "inactive paragraph input blocked font scope");
                    }
                    finally { pane.Shutdown(); }
                }
            });
        }
    }
}

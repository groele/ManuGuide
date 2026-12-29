using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private sealed class TrialView
        {
            internal readonly JournalRevisionDialog Form;
            internal readonly TabControl Tabs;
            internal readonly TextBox Sample, Details;
            internal readonly Button Run, Clear, Accept;
            internal readonly TextBlock Status;

            internal TrialView(JournalRevisionDialog form)
            {
                Form = form;
                Tabs = form.Children.OfType<TabControl>().Single();
                var tab = Tabs.Items.OfType<TabItem>().Single(i => Equals(i.Header, "样稿试跑"));
                var host = (Grid)((ScrollViewer)tab.Content).Content;
                Sample = host.Children.OfType<TextBox>().Single(item => !item.IsReadOnly);
                Details = host.Children.OfType<TextBox>().Single(item => item.IsReadOnly);
                Status = host.Children.OfType<TextBlock>().Single(item => item.FontWeight == FontWeights.SemiBold);
                var buttons = host.Children.OfType<DockPanel>().Single().Children.OfType<Button>();
                Run = buttons.Single(item => Equals(item.Content, "开始试跑"));
                Clear = buttons.Single(item => Equals(item.Content, "清空"));
                Accept = form.Children.OfType<StackPanel>().Single().Children.OfType<Button>().First();
            }

            internal void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        }

        private static void RunJournalTrialDialogTests()
        {
            const string sample = "Introduction\r\nA SECRET behaviour sample.";
            RunBackupTest("Journal trial is optional, isolated and can be erased without leaving undo history", async root =>
            {
                var current = JournalFileSample();
                var incoming = current.Copy();
                var settings = RevisionSettings(current);
                var view = new TrialView(new JournalRevisionDialog(settings, current, incoming, root));
                CheckBackup(view.Accept.IsEnabled && !view.Run.IsEnabled && !view.Clear.IsEnabled &&
                    view.Form.Children.OfType<TextBlock>().Any(i => i.Text == JournalPreflight.Inspect(view.Form.Candidate).Summary),
                    "compatibility or optional import state missing");
                view.Form.OpenTrial(sample);
                var running = view.Form.RunTrialAsync();
                CheckBackup(!view.Accept.IsEnabled && (string)view.Run.Content == "取消试跑", "busy commands");
                await running;
                CheckBackup(view.Details.Text.Contains("副本") && view.Details.Text.Contains("当前") &&
                    !view.Details.Text.Contains("SECRET") && !view.Details.Text.Contains("behaviour") &&
                    view.Accept.IsEnabled && !view.Form.Candidate.Rules.Single().AllowFix &&
                    settings.JournalStandards.Count == 1 && current.Rules.Single().AllowFix && incoming.Rules.Single().AllowFix &&
                    !Directory.EnumerateFileSystemEntries(root).Any(), "trial leaked text or wrote preferences");
                view.Sample.AppendText(" changed");
                CheckBackup(view.Details.Text.Length == 0, "edited sample kept stale result");
                view.Click(view.Clear);
                CheckBackup(view.Sample.Text.Length == 0 && !view.Sample.CanUndo && !view.Run.IsEnabled &&
                    view.Accept.IsEnabled, "discarded text can be restored");
                view.Form.CloseTrial();
            });

            RunBackupTest("Journal trial rejects oversized text, field controls and empty samples without a silent subset", async root =>
            {
                var incoming = JournalFileSample();
                var form = new JournalRevisionDialog(new PluginSettings(), null, incoming, root);
                var view = new TrialView(form);
                form.OpenTrial(" \t\r\n");
                CheckBackup(!view.Run.IsEnabled, "blank sample accepted");
                view.Sample.Text = new string('x', JournalTrial.MaxCharacters);
                CheckBackup(view.Run.IsEnabled, "exact boundary rejected");
                view.Sample.AppendText("x");
                await form.RunTrialAsync();
                CheckBackup(view.Sample.Text.Length == JournalTrial.MaxCharacters + 1 && !view.Run.IsEnabled &&
                    view.Status.Text.Contains("超过") && view.Details.Text == "", "oversized sample truncated or scanned");
                view.Sample.Text = "SECRET\u0013FIELD";
                CheckBackup(!view.Run.IsEnabled && view.Status.Text.Contains("域标记") &&
                    !view.Status.Text.Contains("SECRET"), "unsafe field preview");
                view.Sample.Text = "ADDIN ZOTERO_ITEM CSL_CITATION { SECRET }";
                CheckBackup(!view.Run.IsEnabled && !view.Status.Text.Contains("SECRET"), "raw citation allowed");
                view.Sample.Text = sample;
                await form.RunTrialAsync();
                CheckBackup(view.Details.Text.Contains("副本") && !view.Details.Text.Contains("当前　"),
                    "trial without current journal failed");
                form.CloseTrial();
            });

            RunBackupTest("Edit, cancellation, history change and close prevent late journal trial results", async root =>
            {
                var journal = JournalFileSample();
                var history = new JournalRevisionHistory(journal.Id, root);
                history.Save(journal);
                var another = journal.Copy();
                another.Rules[0].Replacement = "behaviours";
                history.Save(another);
                var view = new TrialView(new JournalRevisionDialog(RevisionSettings(journal), journal, null, root));
                var versions = view.Form.Children.OfType<DockPanel>().SelectMany(i => i.Children.OfType<ComboBox>()).Single();
                view.Form.OpenTrial(sample);
                var edited = view.Form.RunTrialAsync();
                view.Sample.AppendText(" updated");
                await edited;
                CheckBackup(view.Details.Text.Length == 0 && view.Accept.IsEnabled, "edit race");
                var cancelled = view.Form.RunTrialAsync();
                view.Click(view.Run);
                await cancelled;
                CheckBackup(view.Status.Text.Contains("已取消") && view.Details.Text.Length == 0, "cancel race");
                var changed = view.Form.RunTrialAsync();
                versions.SelectedIndex = 1 - versions.SelectedIndex;
                await changed;
                CheckBackup(view.Details.Text.Length == 0 && view.Tabs.SelectedIndex == 0 && view.Accept.IsEnabled,
                    "previous local version won");
                view.Form.OpenTrial(sample);
                var closed = view.Form.RunTrialAsync();
                view.Form.CloseTrial();
                await closed;
                CheckBackup(view.Details.Text.Length == 0 && view.Sample.Text.Length == 0 && !view.Accept.IsEnabled &&
                    !view.Sample.CanUndo && !view.Run.IsEnabled, "closed dialog retained user data");
            });

            RunBackupTest("Narrow journal trial pages preserve controls and a scrollable result", root =>
            {
                var current = JournalFileSample();
                var view = new TrialView(new JournalRevisionDialog(RevisionSettings(current), current, current.Copy(), root));
                view.Form.OpenTrial(sample);
                foreach (var size in new[] { new Size(342, 371), new Size(480, 480), new Size(610, 610) })
                {
                    view.Form.Measure(size);
                    view.Form.Arrange(new Rect(size));
                    view.Form.UpdateLayout();
                    CheckBackup(view.Form.DesiredSize.Width <= size.Width && view.Sample.ActualHeight >= 54 &&
                        view.Details.ActualHeight >= 70 && view.Clear.ActualWidth >= 70 && view.Run.ActualWidth >= 70 &&
                        view.Clear.TranslatePoint(new Point(), view.Form).X >= 0 &&
                        view.Run.TranslatePoint(new Point(view.Run.ActualWidth, 0), view.Form).X <= size.Width &&
                        (size.Width < 600 || ((ScrollViewer)((TabItem)view.Tabs.SelectedItem).Content).ScrollableHeight <= 1),
                        "trial actions cropped");
                }
                view.Form.CloseTrial();
                return Task.CompletedTask;
            });
        }
    }
}

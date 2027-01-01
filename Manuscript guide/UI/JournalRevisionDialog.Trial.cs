using System;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed partial class JournalRevisionDialog
    {
        private void AddTrialTab()
        {
            var layout = new Grid { Margin = new Thickness(6, 0, 6, 4), MinHeight = 262 };
            layout.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            layout.RowDefinitions.Add(new RowDefinition { Height = new GridLength(2, GridUnitType.Star), MinHeight = 56, MaxHeight = 136 });
            layout.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            layout.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            layout.RowDefinitions.Add(new RowDefinition { Height = new GridLength(3, GridUnitType.Star), MinHeight = 74 });
            void Row(UIElement item, int index)
            {
                Grid.SetRow(item, index);
                layout.Children.Add(item);
            }
            Row(Label("可选 · 粘贴纯文字，仅在本机试跑，不保存样稿。"), 0);
            AutomationProperties.SetName(sample, "试跑样稿");
            sample.ToolTip = "最多 50,000 个字符。按 Ctrl+Enter 试跑，按 Esc 取消试跑。";
            sample.TextChanged += (sender, args) => InvalidateTrial();
            DataObject.AddPastingHandler(sample, RejectLongPaste);
            Row(sample, 1);
            var bar = new DockPanel { Margin = new Thickness(0, 6, 0, 3) };
            run.ToolTip = "Ctrl+Enter 开始，Esc 取消";
            run.Click += async (sender, args) =>
            {
                if (request != null) InvalidateTrial("试跑已取消。");
                else await RunTrialAsync();
            };
            clear.Click += (sender, args) => { EraseSample(); sample.Focus(); };
            foreach (var button in new[] { run, clear })
            {
                SetDock(button, Dock.Right);
                bar.Children.Add(button);
            }
            length.VerticalAlignment = VerticalAlignment.Center;
            bar.Children.Add(length);
            Row(bar, 2);
            AutomationProperties.SetLiveSetting(trialStatus, AutomationLiveSetting.Polite);
            Row(trialStatus, 3);
            AutomationProperties.SetName(trialDetails, "试跑对比结果");
            Row(trialDetails, 4);
            // A small Word work area still exposes the entire form through a single outer scroll.
            var scroll = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, Content = layout, Focusable = false };
            scroll.SizeChanged += (sender, args) =>
            {
                // Grid.Height excludes its margin. Counting the bottom padding twice adds an
                // otherwise unnecessary scrollbar even when the entire trial fits.
                layout.MinHeight = scroll.ActualWidth < 380 ? 262 : 228;
                layout.Height = Math.Max(layout.MinHeight, scroll.ActualHeight - layout.Margin.Bottom);
            };
            trial.Content = scroll;
            tabs.Items.Add(trial);
            PreviewKeyDown += async (sender, args) =>
            {
                if (args.Key == Key.Escape && request != null)
                {
                    args.Handled = true;
                    InvalidateTrial("试跑已取消。");
                }
                else if (trial.IsSelected && args.Key == Key.Enter && Keyboard.Modifiers == ModifierKeys.Control)
                {
                    args.Handled = true;
                    if (request == null && run.IsEnabled) await RunTrialAsync();
                }
            };
        }

        private void RejectLongPaste(object sender, DataObjectPastingEventArgs args)
        {
            string incomingText;
            try { incomingText = args.DataObject.GetData(DataFormats.UnicodeText) as string; }
            catch (Exception error) when (error is System.Runtime.InteropServices.ExternalException ||
                error is InvalidOperationException || error is ArgumentException || error is NotSupportedException)
            {
                args.CancelCommand();
                InvalidateTrial("无法读取剪贴板，请重新复制可见正文。");
                return;
            }
            if (incomingText == null || incomingText.Length <= JournalTrial.MaxCharacters - sample.Text.Length + sample.SelectionLength) return;
            args.CancelCommand();
            InvalidateTrial("粘贴后将超过 50,000 个字符，已保留原输入。");
        }

        private void EraseSample()
        {
            // Clear the undo stack as well, so Ctrl+Z cannot retrieve a discarded sample.
            sample.IsUndoEnabled = false;
            sample.Clear();
            sample.IsUndoEnabled = true;
            InvalidateTrial();
        }

        private void ReviewTrial(JournalTrialResult result)
        {
            if (review == null) return;
            if (closed || Candidate == null)
            {
                review.Clear();
                return;
            }
            string text = reviewBase + Environment.NewLine + Environment.NewLine;
            if (result == null) text += "暂无试跑结果。可在样稿试跑页粘贴可见文字进行对照。";
            else
            {
                text += "样稿试跑 · " + result.Summary;
                if (result.Delta != null) text += Environment.NewLine + result.Delta.Summary;
                text += Environment.NewLine + "试跑仅比较同一段文字。范围变更不能视作修复，未核验内容请另行复核。";
            }
            review.Text = text;
            review.ScrollToHome();
        }

        internal async Task RunTrialAsync()
        {
            if (closed || Candidate == null || request != null || !run.IsEnabled) return;
            var text = sample.Text;
            var before = current?.Copy();
            var after = Candidate.Copy();
            using (var task = new CancellationTokenSource())
            {
                request = task;
                EnableActions();
                trialDetails.Clear();
                ReviewTrial(null);
                trialStatus.Text = "正在试跑…";
                try
                {
                    var token = task.Token;
                    // Let an immediate edit or cancel supersede this request before starting work.
                    await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
                    token.ThrowIfCancellationRequested();
                    var result = await Task.Run(() => JournalTrial.Run(before, after, text, token), token);
                    if (request != task) return;
                    trialStatus.Text = result.Summary;
                    trialDetails.Text = result.Details;
                    trialDetails.ScrollToHome();
                    ReviewTrial(result);
                }
                catch (OperationCanceledException)
                {
                    if (request == task) trialStatus.Text = "试跑已取消。";
                }
                catch (Exception error) when (!(error is OutOfMemoryException))
                {
                    if (request == task) trialStatus.Text = "试跑未完成，请检查样稿和规则后重试。";
                }
                finally
                {
                    if (request == task) { request = null; EnableActions(); }
                }
            }
        }

        internal void CloseTrial()
        {
            closed = true;
            EraseSample();
        }
    }
}

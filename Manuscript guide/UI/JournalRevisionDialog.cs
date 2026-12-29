using System;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    // The dialog can write a snapshot explicitly. Only the pane may commit a new journal.
    internal sealed class JournalRevisionDialog : DockPanel
    {
        private readonly PluginSettings settings;
        private readonly JournalStandard current;
        private readonly JournalRevisionHistory history;
        private readonly ComboBox versions = new ComboBox { MinHeight = 29, Padding = new Thickness(6, 4, 4, 4) };
        private readonly Button save = ActionButton("保留当前版本");
        private readonly Button accept = ActionButton("导入副本");
        private readonly Button cancel = ActionButton("取消");
        private readonly TextBlock heading = Label("", true);
        private readonly TextBlock summary = Label("");
        private readonly TextBlock status = Label("");
        private readonly TabControl tabs = new TabControl { Margin = new Thickness(0, 10, 0, 6) };
        private readonly TextBox details, incoming, review;
        private string reviewBase;
        private readonly TabItem trial = new TabItem { Header = "样稿试跑" };
        private readonly TextBox sample = new TextBox
        {
            TextWrapping = TextWrapping.Wrap, AcceptsReturn = true, AllowDrop = false,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Padding = new Thickness(8, 5, 8, 5)
        };
        private readonly TextBox trialDetails = new TextBox
        {
            IsReadOnly = true, IsUndoEnabled = false, AcceptsReturn = true, TextWrapping = TextWrapping.Wrap,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, BorderThickness = new Thickness(0),
            Padding = new Thickness(8, 5, 8, 5)
        };
        private readonly TextBlock trialStatus = Label("", true);
        private readonly TextBlock length = Label("");
        private readonly Button run = ActionButton("开始试跑");
        private readonly Button clear = ActionButton("清空");
        private CancellationTokenSource request;
        private bool validSample;
        private bool closed;
        internal JournalStandard Candidate { get; private set; }

        private static Button ActionButton(string text) => new Button
        {
            Content = text, MinWidth = 76, Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(6, 0, 0, 0)
        };

        private static TextBlock Label(string text, bool strong = false) => new TextBlock
        {
            Text = text, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 3),
            FontWeight = strong ? FontWeights.SemiBold : FontWeights.Normal
        };

        // Local styles only. High-contrast mode keeps the system tab and keyboard-focus visuals.
        private void StyleTabs()
        {
            if (SystemParameters.HighContrast) return;
            tabs.SetResourceReference(Control.BorderBrushProperty, "PaneLine");
            tabs.SetResourceReference(Control.BackgroundProperty, "PaneSurface");
            var frame = new FrameworkElementFactory(typeof(Border));
            frame.SetValue(Border.PaddingProperty, new Thickness(8, 6, 8, 5));
            frame.SetValue(Border.BorderThicknessProperty, new Thickness(0, 0, 0, 2));
            frame.SetBinding(Border.BackgroundProperty, new System.Windows.Data.Binding("Background")
                { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
            frame.SetBinding(Border.BorderBrushProperty, new System.Windows.Data.Binding("BorderBrush")
                { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
            var title = new FrameworkElementFactory(typeof(ContentPresenter), "TabHeading");
            title.SetValue(ContentPresenter.ContentSourceProperty, "Header");
            frame.AppendChild(title);
            var style = new Style(typeof(TabItem));
            var template = new ControlTemplate(typeof(TabItem)) { VisualTree = frame };
            // A FontWeight setter on the whole tab would also make the sample and results bold.
            var selected = new Trigger { Property = TabItem.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(System.Windows.Documents.TextElement.FontWeightProperty,
                FontWeights.SemiBold, "TabHeading"));
            template.Triggers.Add(selected);
            style.Setters.Add(new Setter(Control.TemplateProperty, template));
            style.Setters.Add(new Setter(Control.ForegroundProperty, new DynamicResourceExtension("PaneText")));
            style.Setters.Add(new Setter(Control.BackgroundProperty, new DynamicResourceExtension("PaneSurface")));
            foreach (var property in new[] { IsMouseOverProperty, IsKeyboardFocusedProperty, TabItem.IsSelectedProperty })
            {
                var active = new Trigger { Property = property, Value = true };
                active.Setters.Add(new Setter(Control.BackgroundProperty, new DynamicResourceExtension("PaneHover")));
                if (property != IsMouseOverProperty)
                    active.Setters.Add(new Setter(Control.BorderBrushProperty, new DynamicResourceExtension("PanePrimary")));
                style.Triggers.Add(active);
            }
            var disabled = new Trigger { Property = IsEnabledProperty, Value = false };
            disabled.Setters.Add(new Setter(Control.ForegroundProperty, new DynamicResourceExtension("PaneDisabled")));
            style.Triggers.Add(disabled);
            tabs.ItemContainerStyle = style;
        }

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

        private void EnableActions()
        {
            bool allowed = Candidate != null && !closed;
            bool busy = request != null;
            accept.IsEnabled = allowed && !busy;
            save.IsEnabled = !closed && !busy;
            trial.IsEnabled = allowed;
            clear.IsEnabled = allowed && sample.Text.Length > 0;
            run.IsEnabled = allowed && (busy || validSample);
            run.Content = busy ? "取消试跑" : "开始试跑";
        }

        private void InvalidateTrial(string message = null)
        {
            var old = request;
            request = null;
            old?.Cancel();
            trialDetails.Clear();
            ReviewTrial(null);
            string text = sample.Text;
            length.Text = $"{text.Length:N0} / {JournalTrial.MaxCharacters:N0}";
            bool tooLong = text.Length > JournalTrial.MaxCharacters;
            bool containsField = !tooLong && JournalTrial.ContainsFieldCode(text);
            validSample = !tooLong && !containsField && !string.IsNullOrWhiteSpace(text);
            trialStatus.Text = message ?? (tooLong ? "超过 50,000 个字符，请缩短样稿。" : containsField
                ? "样稿含域标记，请复制可见正文。" : "纯文字试跑不核验字形和版式。");
            EnableActions();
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

        internal void OpenTrial(string initialText = null)
        {
            if (closed || Candidate == null) return;
            tabs.SelectedItem = trial;
            if (initialText != null) sample.Text = initialText;
            sample.Focus();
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

        private TextBox AddTab(string title, string content)
        {
            var field = new TextBox
            {
                Text = content, IsReadOnly = true, TextWrapping = TextWrapping.Wrap, BorderThickness = new Thickness(0),
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Padding = new Thickness(8), AcceptsReturn = true
            };
            AutomationProperties.SetName(field, title);
            tabs.Items.Add(new TabItem { Header = title, Content = field, Padding = new Thickness(9, 5, 9, 5) });
            return field;
        }

        private void Place(UIElement item, Dock dock)
        {
            SetDock(item, dock);
            Children.Add(item);
        }

        internal JournalRevisionDialog(PluginSettings settings, JournalStandard current, JournalStandard external,
            string historyRoot = null)
        {
            VersionAppearance.Apply(this, accept);
            this.settings = settings;
            this.current = current;
            Margin = new Thickness(16, 10, 16, 14);
            var actions = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 8, 0, 0) };
            cancel.IsCancel = true;
            accept.IsEnabled = false;
            actions.Children.Add(accept);
            actions.Children.Add(cancel);
            Place(actions, Dock.Bottom);
            Place(Label("仅添加未启用的副本。修复权限须重新授权。"), Dock.Bottom);
            if (external == null) Place(status, Dock.Bottom);
            var baseline = Label(current == null ? "对照方案　空白方案" : "对照方案　" + current.Name + "（已保存内容）");
            foreach (var title in new[] { heading, baseline })
            {
                title.TextWrapping = TextWrapping.NoWrap;
                title.TextTrimming = TextTrimming.CharacterEllipsis;
            }
            baseline.ToolTip = baseline.Text;
            Place(baseline, Dock.Top);
            if (external == null)
            {
                history = new JournalRevisionHistory(current.Id, historyRoot);
                var bar = new DockPanel { Margin = new Thickness(0, 5, 0, 6) };
                SetDock(save, Dock.Right);
                bar.Children.Add(save);
                AutomationProperties.SetName(versions, "选择本机保留的版本");
                bar.Children.Add(versions);
                Place(bar, Dock.Top);
                accept.Content = "恢复为副本";
                save.ToolTip = "保留当前已保存的规则、版式和脚本，清除修复权限。";
                versions.SelectionChanged += (sender, args) => SelectRecord();
                save.Click += (sender, args) => SaveSnapshot();
            }
            Place(heading, Dock.Top);
            Place(summary, Dock.Top);
            StyleTabs();
            details = AddTab("差异", "");
            AddTrialTab();
            review = AddTab("复核", "");
            review.IsUndoEnabled = false;
            review.ToolTip = "仅含核对状态、日期和计数。按 Ctrl+A 全选，按 Ctrl+C 复制给团队。";
            AutomationProperties.SetName(review, "团队复核摘要，按 Ctrl+A 全选并用 Ctrl+C 复制");
            tabs.SelectionChanged += (sender, args) =>
            {
                // A screenshot of the shareable page must not reveal either profile
                // name or a private history directory in a surrounding tooltip.
                bool sharing = tabs.SelectedItem is TabItem active && active.Content == review;
                baseline.Visibility = heading.Visibility = sharing ? Visibility.Collapsed : Visibility.Visible;
                ToolTipService.SetIsEnabled(status, !sharing);
            };
            AddTab("原脚本", current?.RuleScript ?? "");
            incoming = AddTab("副本脚本", "");
            Children.Add(tabs);
            if (history == null) Display(external);
            else RefreshVersions();
        }

        private void Display(JournalStandard source)
        {
            var preview = new JournalRevision(settings, current, source);
            Candidate = preview.Candidate;
            heading.Text = "副本名称　" + Candidate.Name;
            heading.ToolTip = heading.Text;
            summary.Text = preview.Preflight.Summary;
            reviewBase = preview.Review;
            details.Text = preview.Summary + "\n\n" + preview.Details;
            incoming.Text = Candidate.RuleScript;
            tabs.SelectedIndex = 0;
            details.ScrollToHome();
            incoming.ScrollToHome();
            InvalidateTrial();
        }

        private void ClearPreview(string message)
        {
            Candidate = null;
            reviewBase = "";
            accept.IsEnabled = false;
            heading.Text = message;
            heading.ToolTip = message;
            InvalidateTrial();
            summary.Text = incoming.Text = details.Text = "";
            tabs.SelectedIndex = 0;
        }

        private void SelectRecord()
        {
            if (!(versions.SelectedItem is JournalRevisionHistory.Record record))
            {
                ClearPreview("还没有保留版本。点击“保留当前版本”后，日后可在这里查看差异。");
                return;
            }
            try { Display(history.Read(record)); }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                ClearPreview("无法恢复该版本。请查看下方说明。");
                details.Text = ex.Data["ScriptLine"] is int line && line > 0
                    ? $"保存的脚本第 {line} 行无效，请核对原方案或选择其他版本。"
                    : "版本文件不可读、内容无效或与所选期刊不符。请确认文件可用，或选择其他版本。";
            }
        }

        private void RefreshVersions(string select = null)
        {
            var records = history.List();
            versions.ItemsSource = records;
            versions.SelectedItem = records.FirstOrDefault(r => r.FileName == select) ?? records.FirstOrDefault();
            versions.IsEnabled = records.Count != 0;
            if (records.Count == 0) SelectRecord();
            status.Text = $"本机保留 {records.Count} 个版本，删除期刊后版本文件仍保留。";
            status.ToolTip = history.Folder;
            if (!tabs.Items.OfType<TabItem>().Any(tab => Equals(tab.Header, "位置")))
                AddTab("位置", "版本只保存在本机。可从下列目录复制或备份 JSON 文件，也可通过“导入”读取其他方案的版本。\n\n" +
                    history.Folder);
        }

        internal void SaveSnapshot()
        {
            try { RefreshVersions(history.Save(current)); }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                status.Text = "无法保留或读取本机版本。请确认目录权限和磁盘空间后重试。";
            }
        }

        internal static JournalStandard Show(DependencyObject owner, PluginSettings settings,
            JournalStandard current, JournalStandard external = null)
        {
            var form = new JournalRevisionDialog(settings, current, external);
            var dialog = new Window
            {
                Title = external == null ? "期刊规范 · 本机版本" : "期刊规范 · 导入预览",
                Width = Math.Min(640, Math.Max(358, SystemParameters.WorkArea.Width - 32)),
                Height = Math.Min(650, Math.Max(410, SystemParameters.WorkArea.Height - 42)),
                MinWidth = 358, MinHeight = 410, WindowStartupLocation = WindowStartupLocation.CenterOwner,
                FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"), FontSize = 13, Content = form,
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                ShowInTaskbar = false, UseLayoutRounding = true
            };
            VersionAppearance.Surface(dialog);
            if (PresentationSource.FromDependencyObject(owner) is HwndSource host)
                new WindowInteropHelper(dialog).Owner = host.Handle;
            form.accept.Click += (sender, args) =>
            {
                if (form.accept.IsEnabled && form.Candidate != null) dialog.DialogResult = true;
            };
            dialog.ContentRendered += (sender, args) => form.details.Focus();
            try { return dialog.ShowDialog() == true ? form.Candidate : null; }
            finally { form.CloseTrial(); }
        }
    }
}

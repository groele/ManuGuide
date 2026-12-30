using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal delegate Task<bool> RestoreParagraphAction(Window owner, string source, string candidate, CancellationToken token);

    internal sealed class ManuscriptParagraphPreview : Window
    {
        internal readonly PreviewPane Original, Candidate;
        internal readonly Button Confirm, Cancel;

        internal ManuscriptParagraphPreview(string source, ManuscriptParagraphRestore preview)
            : this(source, preview.DocumentPath, preview.Original, preview.Candidate) { }

        internal ManuscriptParagraphPreview(string source, string path, string original, string candidate)
        {
            Title = "恢复到 Word 选区";
            AutomationProperties.SetName(this, Title + " · " + System.IO.Path.GetFileName(path));
            WindowStartupLocation = WindowStartupLocation.CenterOwner;
            ShowInTaskbar = false;
            Width = Math.Min(740, SystemParameters.WorkArea.Width * .94);
            Height = Math.Min(560, SystemParameters.WorkArea.Height * .92);
            MinWidth = Math.Min(460, Width);
            MinHeight = Math.Min(425, Height);
            var body = new DockPanel { Margin = new Thickness(20, 16, 20, 16) };
            Confirm = new Button { Content = "创建恢复点并替换", Padding = new Thickness(14, 6, 14, 6), TabIndex = 21 };
            Cancel = new Button { Content = "取消", IsCancel = true, MinWidth = 80, Margin = new Thickness(8, 0, 0, 0), TabIndex = 20 };
            // Enter must never authorize a replacement simply by opening this dialog.
            Confirm.Click += (s, e) => DialogResult = true;
            AutomationProperties.SetAutomationId(Confirm, "ConfirmParagraphRestore");
            AutomationProperties.SetAutomationId(Cancel, "CancelParagraphRestore");
            AutomationProperties.SetName(Confirm, "创建恢复点并用来源整段纯文本替换 Word 选区");
            AutomationProperties.SetHelpText(Confirm, path + "。来源为" + source + "。不会自动保存稿件，可按 Ctrl+Z 一次撤销。");
            AutomationProperties.SetHelpText(Cancel, "按 Esc 取消，不修改 Word 文档。");
            VersionAppearance.Apply(this, Confirm);
            var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 14, 0, 0) };
            buttons.Children.Add(Confirm);
            buttons.Children.Add(Cancel);
            DockPanel.SetDock(buttons, Dock.Bottom);
            body.Children.Add(buttons);
            var safety = new TextBlock
            {
                Text = "使用整段纯文本替换全部选中文字，保留段落标记。不会带入来源格式、图片或批注。稿件不会自动保存，可按 Ctrl+Z 一次撤销。",
                TextWrapping = TextWrapping.Wrap, Foreground = ComparisonView.Muted, Margin = new Thickness(0, 12, 0, 0)
            };
            DockPanel.SetDock(safety, Dock.Bottom);
            body.Children.Add(safety);
            var panes = new Grid();
            panes.RowDefinitions.Add(new RowDefinition());
            panes.RowDefinitions.Add(new RowDefinition());
            int first = 0;
            while (first < original.Length && first < candidate.Length && original[first] == candidate[first]) first++;
            // Looking at a changed accent or variation selector also needs its base.
            first = Math.Min(ManuscriptParagraphRestore.Boundary(original, first),
                ManuscriptParagraphRestore.Boundary(candidate, first));
            Original = new PreviewPane("Word 当前选区", path, original, "SelectionOriginal", first, 0);
            Candidate = new PreviewPane("将替换为", source, candidate, "SelectionCandidate", first, 1);
            panes.Children.Add(Original);
            panes.Children.Add(Candidate);
            body.Children.Add(panes);
            var surface = new Border { Child = body };
            surface.SetResourceReference(Border.BackgroundProperty, "PaneSurface");
            Content = surface;
            FocusManager.SetFocusedElement(this, Original.Box);
            KeyboardNavigation.SetTabNavigation(body, KeyboardNavigationMode.Cycle);
        }

        // Bound WPF layout costs for large paragraphs. Each side has its own
        // navigation so a short selection remains visible opposite a long source.
        internal sealed class PreviewPane : DockPanel
        {
            internal readonly TextBox Box;
            internal readonly Button Previous, Next, Difference;
            internal readonly TextBlock Position;

            internal PreviewPane(string label, string detail, string text, string id, int first, int row)
            {
                const int size = ComparisonCells.PageSize;
                int pages = Math.Max(1, (text.Length + size - 1) / size);
                int page = 0, tab = row * 10;
                int change = ComparisonCells.PageFor(text, first);
                Margin = new Thickness(0, row == 0 ? 0 : 12, 0, 0);
                Grid.SetRow(this, row);
                Button Command(string title, string suffix, int order)
                {
                    var button = new Button { Content = title, TabIndex = tab + order, MinHeight = 26, FontSize = 12,
                        Padding = new Thickness(7, 2, 7, 2), Margin = new Thickness(4, 0, 0, 0) };
                    AutomationProperties.SetName(button, label + "，" + title);
                    AutomationProperties.SetAutomationId(button, id + suffix);
                    return button;
                }
                var toolbar = new DockPanel();
                var commands = new StackPanel { Orientation = Orientation.Horizontal };
                Previous = Command("上一节", "Previous", 1);
                Next = Command("下一节", "Next", 2);
                Difference = Command("首处差异", "Difference", 3);
                Position = new TextBlock { VerticalAlignment = VerticalAlignment.Center, FontSize = 12,
                    Foreground = ComparisonView.Muted, Margin = new Thickness(6, 0, 2, 0) };
                AutomationProperties.SetLiveSetting(Position, AutomationLiveSetting.Polite);
                if (pages > 1)
                {
                    commands.Children.Add(Previous);
                    commands.Children.Add(Position);
                    commands.Children.Add(Next);
                }
                commands.Children.Add(Difference);
                SetDock(commands, Dock.Right);
                toolbar.Children.Add(commands);
                var heading = new TextBlock { Text = label, FontWeight = FontWeights.SemiBold, FontSize = 15 };
                heading.VerticalAlignment = VerticalAlignment.Center;
                toolbar.Children.Add(heading);
                var context = new TextBlock { Text = row == 0 ? System.IO.Path.GetFileName(detail) + "   ·   " +
                    System.IO.Path.GetDirectoryName(detail) : detail, ToolTip = ManuscriptVersionDialog.WrappedTip(detail),
                    TextTrimming = TextTrimming.CharacterEllipsis, Foreground = ComparisonView.Muted, Margin = new Thickness(0, 3, 0, 6) };
                SetDock(toolbar, Dock.Top);
                SetDock(context, Dock.Top);
                Children.Add(toolbar);
                Children.Add(context);
                Box = new TextBox { IsReadOnly = true, IsReadOnlyCaretVisible = true, IsUndoEnabled = false, TabIndex = tab,
                    TextWrapping = TextWrapping.Wrap, Padding = new Thickness(10, 6, 10, 6),
                    HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
                AutomationProperties.SetAutomationId(Box, id);
                AutomationProperties.SetHelpText(Box, detail + (pages > 1 ? "。按 Ctrl+PageUp 或 Ctrl+PageDown 分节查看，确认时使用全部文字。" : ""));
                Children.Add(Box);
                void Reveal()
                {
                    int line = Box.GetLineIndexFromCharacterIndex(Box.CaretIndex);
                    if (line >= 0) Box.ScrollToLine(Math.Max(0, line - 1));
                }
                void Display(int target, bool locate = false)
                {
                    if (target < 0 || target >= pages) return;
                    page = target;
                    int start = ManuscriptParagraphRestore.Boundary(text, page * size);
                    int end = ManuscriptParagraphRestore.Boundary(text, (page + 1) * size);
                    Box.Text = text.Substring(start, end - start);
                    Box.CaretIndex = locate ? Math.Max(0, Math.Min(first - start, Box.Text.Length)) : 0;
                    Previous.IsEnabled = page > 0;
                    Next.IsEnabled = page + 1 < pages;
                    AutomationProperties.SetName(Box, label + (pages > 1 ? $"，第 {page + 1} 节，共 {pages} 节" : "") + "，" + detail);
                    ComparisonView.Announce(Position, $"{page + 1} / {pages}");
                    if (Box.IsLoaded) Reveal();
                }
                Box.Loaded += (s, e) => Reveal();
                Box.PreviewKeyDown += (s, e) =>
                {
                    if (Keyboard.Modifiers != ModifierKeys.Control || pages == 1 ||
                        (e.Key != Key.PageDown && e.Key != Key.PageUp)) return;
                    Display(page + (e.Key == Key.PageDown ? 1 : -1));
                    e.Handled = true;
                };
                Previous.Click += (s, e) => Display(page - 1);
                Next.Click += (s, e) => Display(page + 1);
                Difference.Click += (s, e) => { Display(change, true); Box.Focus(); };
                Display(change, true);
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    internal sealed partial class ComparisonView
    {
        internal bool HandleKey(Key key, ModifierKeys modifiers)
        {
            if (key == Key.F && modifiers == ModifierKeys.Control && Find.IsEnabled) { OpenFind(); return true; }
            if (key == Key.Escape) return CloseFind();
            bool backwards = modifiers.HasFlag(ModifierKeys.Shift);
            if (key == Key.F7) { Jump(backwards ? -1 : 1); return true; }
            if (searchBar.Visibility == Visibility.Visible && (key == Key.F3 || key == Key.Enter && Query.IsKeyboardFocused))
            {
                MoveMatch(backwards ? -1 : 1);
                return true;
            }
            return false;
        }

        private static Button Command(string label, string tip, Action action)
        {
            var button = new Button { Content = label, MinWidth = 58, Padding = new Thickness(12,4,12,4),
                Margin = new Thickness(8,0,0,0), ToolTip = tip };
            button.Click += (s,e) => action();
            return button;
        }

        private void OpenFind()
        {
            if (searchBar.Visibility != Visibility.Visible)
            {
                searchBar.Visibility = Visibility.Visible;
                RunSearch(null, false);
            }
            Query.Focus();
            Query.SelectAll();
        }

        internal bool CloseFind()
        {
            if (searchBar.Visibility != Visibility.Visible) return false;
            searchBar.Visibility = Visibility.Collapsed;
            Query.Clear();
            Body.Focus();
            return true;
        }

        private void ApplyFilter()
        {
            var selected = Body.SelectedItem as ComparisonRow;
            bool changesOnly = Filter.IsChecked == true;
            Body.ItemsSource = changesOnly ? model.Changes : model.Rows;
            if (selected != null && (!changesOnly || selected.Changed)) SelectRow(selected);
            else Jump(0);
            if (searchBar.Visibility == Visibility.Visible) RunSearch(CurrentHit, false);
        }

        private void UpdateHeaders()
        {
            void Title(TextBlock caption, string label, string text)
            {
                caption.Inlines.Clear();
                caption.ToolTip = text;
                caption.Inlines.Add(new Run(label + "    ") { FontWeight = FontWeights.SemiBold, Foreground = Muted });
                caption.Inlines.Add(new Run(text));
            }
            Title(leftCaption, "原稿", reversed ? comparison : original);
            Title(rightCaption, "对照稿", reversed ? original : comparison);
            metrics.Text = $"改写 {model.Changes.Count - inserted - deleted}    新增 {(reversed ? deleted : inserted)}    删除 {(reversed ? inserted : deleted)}";
            position.ToolTip = metrics.Text;
        }

        private void SwapSides()
        {
            reversed = !reversed;
            UpdateHeaders();
            UpdateParagraphActions();
            if (searchBar.Visibility == Visibility.Visible) RunSearch(CurrentHit, false);
            else Mark(null);
        }

        private void RunSearch(ComparisonHit previous, bool delay)
        {
            pending?.Cancel();
            matches = null;
            FindPrevious.IsEnabled = FindNext.IsEnabled = false;
            Mark(null);
            string query = Query.Text;
            if (query.Length == 0)
            {
                MatchCount.Text = Filter.IsChecked == true ? "改动段落" : "两侧" + subject;
                return;
            }
            MatchCount.Text = "查找中…";
            var rows = Filter.IsChecked == true ? model.Changes : model.Rows;
            SearchPending = SearchAsync(query, rows, reversed, previous, delay);
        }

        private async Task SearchAsync(string query, IReadOnlyList<ComparisonRow> rows, bool flip, ComparisonHit previous, bool delay)
        {
            using (var source = new CancellationTokenSource())
            {
                pending = source;
                try
                {
                    ComparisonSearch result;
                    if (model.SearchVolume > 65536)
                    {
                        if (delay) await Task.Delay(125, source.Token);
                        result = await Task.Run(() => new ComparisonSearch(rows, query, flip, source.Token), source.Token);
                    }
                    else result = new ComparisonSearch(rows, query, flip, source.Token);
                    source.Token.ThrowIfCancellationRequested();
                    matches = result;
                    FindPrevious.IsEnabled = FindNext.IsEnabled = matches.Count > 1;
                    if (matches.Count == 0)
                    {
                        MatchCount.Text = Filter.IsChecked == true ? "改动中未找到" : "未找到";
                        return;
                    }
                    hitIndex = Math.Max(0, matches.Locate(previous));
                    MoveMatch(0);
                }
                catch (OperationCanceledException) { }
                finally { if (pending == source) pending = null; }
            }
        }

        private void Mark(ComparisonHit hit)
        {
            CurrentHit = hit;
            SetValue(MarkerProperty, new ComparisonMarker { Reversed = reversed, Hit = hit });
        }

        private void MoveMatch(int direction)
        {
            if (matches == null || matches.Count == 0) return;
            hitIndex = (hitIndex + direction + matches.Count) % matches.Count;
            var hit = matches.At(hitIndex);
            Mark(hit);
            SelectRow(hit.Row);
            MatchCount.Text = $"{hitIndex + 1} / {matches.Count}   {(hit.Left != reversed ? "左栏" : "右栏")}";
        }

        private void SelectRow(ComparisonRow row)
        {
            Body.SelectedItem = row;
            Body.ScrollIntoView(row);
        }

        private void UpdateCount()
        {
            position.Text = !model.Complete ? "未完成比较" : model.Changes.Count == 0 ?
                (model.Summary.StartsWith("两个版本的完整", StringComparison.Ordinal) ? "两个 DOCX 文件完全相同" : "可见正文相同") :
                $"第 {index+1} / {model.Changes.Count} 处改动";
        }

        private void Jump(int delta)
        {
            if (model.Changes.Count == 0) return;
            index = (index + delta + model.Changes.Count) % model.Changes.Count;
            SelectRow(model.Changes[index]);
            UpdateCount();
        }

        internal static Grid Columns()
        {
            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition());
            grid.ColumnDefinitions.Add(new ColumnDefinition());
            return grid;
        }

        private Button ParagraphCommand(bool visualLeft, bool save)
        {
            var button = new Button
            {
                Content = save ? "另存…" : "复制本段",
                FontSize = 12, MinHeight = 28, Padding = new Thickness(7, 2, 7, 2),
                VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(4, 0, 0, 0)
            };
            AutomationProperties.SetAutomationId(button, (save ? "Save" : "Copy") + (visualLeft ? "Left" : "Right") + "Paragraph");
            ToolTipService.SetShowOnDisabled(button, true);
            button.Click += async (s, e) => await ExtractAsync(visualLeft, save);
            return button;
        }

        private Button RestoreCommand(bool visualLeft)
        {
            var button = new Button { Content = "恢复选区…", FontSize = 12, MinHeight = 28,
                Padding = new Thickness(7, 2, 7, 2), VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(4, 0, 0, 0) };
            AutomationProperties.SetAutomationId(button, visualLeft ? "RestoreLeftParagraph" : "RestoreRightParagraph");
            ToolTipService.SetShowOnDisabled(button, true);
            button.Click += async (s, e) => await RestoreToWordAsync(visualLeft);
            return button;
        }

        // Resolve against the data row, never the visible page of a long paragraph,
        // the highlighted search fragment or the inserted/deleted display decorations.
        internal string ParagraphText(bool visualLeft, out int number)
        {
            number = 0;
            if (CopyLeft == null || !(Body.SelectedItem is ComparisonRow row)) return null;
            bool sourceLeft = visualLeft != reversed;
            var text = sourceLeft ? row.Left : row.Right;
            if (string.IsNullOrWhiteSpace(text)) return null;
            number = sourceLeft ? row.LeftNumber : row.RightNumber;
            return text;
        }

        private void UpdateParagraphActions()
        {
            if (CopyLeft == null) return;
            void Update(bool visualLeft, Button copy, Button save, Button restore)
            {
                string side = visualLeft ? "左栏" : "右栏";
                bool available = ParagraphText(visualLeft, out int number) != null;
                string target = side + (available ? $"第 {number} 段" : "");
                string empty = Body.SelectedItem == null ? "请先选择正文段落。" : side + "没有可提取的文字。";
                copy.IsEnabled = save.IsEnabled = available && saving == null;
                AutomationProperties.SetName(copy, "复制" + target + "的纯文本");
                AutomationProperties.SetName(save, "将" + target + "另存为新 Word 文档");
                copy.ToolTip = available ? $"复制{target}的完整纯文本，不含段号、格式、图片或批注。" : empty;
                save.ToolTip = available ? $"将{target}整段纯文本另存为新 DOCX，不更改当前稿件。" : empty;
                if (restore != null)
                {
                    restore.IsEnabled = copy.IsEnabled;
                    string source = visualLeft != reversed ? original : comparison;
                    AutomationProperties.SetName(restore, "预览并将" + target + "恢复到 Word 选区 · " + source);
                    AutomationProperties.SetHelpText(restore, available ? "确认后先创建恢复点，再用整段纯文本替换选区。" : empty);
                    restore.ToolTip = available ? $"预览{target}的纯文本，确认后创建恢复点并替换 Word 选区。" : empty;
                }
            }
            Update(true, CopyLeft, SaveLeft, RestoreLeft);
            Update(false, CopyRight, SaveRight, RestoreRight);
            selectionStatus.Text = saving != null ? "正在校验并另存段落…" : scope;
            selectionStatus.ToolTip = null;
        }

        internal async Task RestoreToWordAsync(bool visualLeft)
        {
            string text = ParagraphText(visualLeft, out int number);
            if (restoreParagraph == null || text == null || saving != null) return;
            string title = visualLeft != reversed ? original : comparison;
            string origin = (visualLeft ? "左栏" : "右栏") + $"第 {number} 段 · {title}";
            using (var source = new CancellationTokenSource())
            {
                saving = source;
                UpdateParagraphActions();
                Announce(selectionStatus, "正在复核 Word 选区和恢复点…");
                string result = "已取消恢复，选区未改动。";
                try
                {
                    if (await restoreParagraph(Window.GetWindow(this), origin, text, source.Token))
                        result = "已创建恢复点并替换选中文字。返回 Word 后可按 Ctrl+Z 一次撤销。";
                }
                catch (OperationCanceledException) { result = "恢复已取消。"; }
                catch (InvalidOperationException error) { result = error.Message; }
                catch (Exception error)
                {
                    System.Diagnostics.Debug.WriteLine(error);
                    result = "无法核实 Word 选区或创建恢复点，请检查文档状态和备份目录。";
                }
                finally
                {
                    saving = null;
                    UpdateParagraphActions();
                    Announce(selectionStatus, result);
                }
            }
        }

        private async Task ExtractAsync(bool visualLeft, bool save)
        {
            string text = ParagraphText(visualLeft, out int number);
            if (text == null || saving != null) return;
            string target = (visualLeft ? "左栏" : "右栏") + $"第 {number} 段";
            selectionStatus.ToolTip = null;
            try
            {
                if (!save)
                {
                    Clipboard.SetText(text, TextDataFormat.UnicodeText);
                    selectionStatus.Text = $"已复制{target}的纯文本。";
                    return;
                }
                var dialog = new SaveFileDialog
                {
                    Title = $"另存{target}的纯文本 · 不含格式、图片或批注",
                    FileName = $"段落摘录_{target}_{DateTime.Now:yyyyMMdd_HHmmss}.docx",
                    Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx",
                    AddExtension = true, CheckPathExists = true, RestoreDirectory = true, OverwritePrompt = false
                };
                if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
                string destination = dialog.FileName;
                using (var source = new CancellationTokenSource())
                {
                    saving = source;
                    UpdateParagraphActions();
                    try
                    {
                        await Task.Run(() => ManuscriptVersionStore.SaveParagraph(text, destination, source.Token), source.Token);
                    }
                    finally
                    {
                        saving = null;
                        UpdateParagraphActions();
                    }
                }
                selectionStatus.Text = $"已另存{target}的纯文本。当前稿件未改动。";
                selectionStatus.ToolTip = destination;
            }
            catch (OperationCanceledException) { selectionStatus.Text = "已取消另存。"; }
            catch (InvalidOperationException error) { selectionStatus.Text = error.Message; }
            catch (Exception error)
            {
                System.Diagnostics.Debug.WriteLine(error);
                selectionStatus.Text = save ? "另存失败，请选择可写目录和新的文件名。" : "剪贴板暂不可用，请稍后再试。";
            }
        }

        private static TextBlock Caption(Grid grid, int col, Button copy, Button save, Button restore)
        {
            var caption = new TextBlock { TextTrimming = TextTrimming.CharacterEllipsis,
                Foreground = Ink, Margin = new Thickness(16,12,8,12) };
            AutomationProperties.SetAutomationId(caption, col == 0 ? "ComparisonLeft" : "ComparisonRight");
            var panel = new DockPanel { Margin = new Thickness(0, 0, 8, 0) };
            if (copy != null)
            {
                if (restore != null)
                {
                    SetDock(restore, Dock.Right);
                    panel.Children.Add(restore);
                }
                SetDock(save, Dock.Right);
                SetDock(copy, Dock.Right);
                panel.Children.Add(save);
                panel.Children.Add(copy);
            }
            panel.Children.Add(caption);
            var header = new Border { Child = panel, BorderBrush = Rule, BorderThickness = new Thickness(col,0,0,0) };
            Grid.SetColumn(header, col);
            grid.Children.Add(header);
            return caption;
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    internal sealed partial class PackageAuditDialog
    {
        private void AddDocked(UIElement child, System.Windows.Controls.Dock side) { SetDock(child, side); Children.Add(child); }

        internal void ShowFor(DependencyObject owner)
        {
            window = new Window { Title = "多文件核对 · ManuGuide", Content = this,
                Width = Math.Min(694, SystemParameters.WorkArea.Width), Height = Math.Min(620, SystemParameters.WorkArea.Height),
                MinWidth = Math.Min(480, SystemParameters.WorkArea.Width), MinHeight = Math.Min(500, SystemParameters.WorkArea.Height),
                ShowInTaskbar = false,
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                FontFamily = new FontFamily("Microsoft YaHei UI"), FontSize = 13,
                WindowStartupLocation = WindowStartupLocation.CenterOwner };
            VersionAppearance.Surface(window);
            if (PresentationSource.FromDependencyObject(owner) is HwndSource host)
                new WindowInteropHelper(window).Owner = host.Handle;
            window.Closing += (s, e) => { if (active != null) { e.Cancel = true; CancelRun(); } };
            window.PreviewKeyDown += (s, e) =>
            {
                if (rolePicker.IsDropDownOpen) return; // Let Escape close the picker first.
                if (e.Key == Key.H && Keyboard.Modifiers == ModifierKeys.Control &&
                    localHints.Visibility == Visibility.Visible)
                {
                    e.Handled = true;
                    localHints.IsExpanded = !localHints.IsExpanded;
                    if (localHints.IsExpanded) localScroll.Focus(); else findings.Focus();
                    return;
                }
                if (e.Key != Key.Escape) return;
                e.Handled = true;
                if (active == null) window.Close(); else CancelRun();
            };
            window.ShowDialog();
        }

        private void Pick(PackageRole role)
        {
            var picker = new OpenFileDialog { Multiselect = role != PackageRole.Main, CheckFileExists = true,
                Title = "添加" + Roles[(int)role], Filter = "Word 文档或 UTF-8 文本|*.docx;*.txt" };
            if (picker.ShowDialog(window) != true) return;
            Add(role, picker.FileNames);
        }

        private bool Reject(string message)
        {
            // A failed batch leaves the previous selection and its results intact.
            summary.Text = message;
            return false;
        }

        internal bool Add(PackageRole role, IEnumerable<string> paths)
        {
            if (active != null) return false;
            if (paths == null || (uint)role >= Roles.Length) return Reject("请选择文件及其角色。");
            var incoming = new List<PackageInput>();
            int main = files.FindIndex(f => f.Role == PackageRole.Main);
            bool replacing = role == PackageRole.Main && main >= 0;
            var known = new HashSet<string>(files.Select(f => f.Path), StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (string path in paths)
                {
                    if (string.IsNullOrWhiteSpace(path)) return Reject("路径无效，请重新选择本地文件。");
                    string full = Path.GetFullPath(path);
                    string ext = Path.GetExtension(full);
                    if (!string.Equals(ext, ".txt", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase))
                        return Reject("只支持 DOCX 和 UTF-8 TXT。此次选择未添加。");
                    if (!known.Add(full)) return Reject("该文件已选过。请选择列表中的文件并使用“更改角色”，或去掉重复项后重试。");
                    if (role == PackageRole.Main && incoming.Count != 0)
                        return Reject("一次只能指定一份主稿。");
                    if (files.Count + incoming.Count - (replacing ? 1 : 0) >= PackageAudit.MaxFiles)
                        return Reject($"最多核对 {PackageAudit.MaxFiles} 个文件。已选 {files.Count} 个，此次选择未添加。");
                    incoming.Add(new PackageInput(role, full));
                }
            }
            catch (Exception e) when (e is ArgumentException || e is NotSupportedException || e is IOException ||
                e is System.Security.SecurityException || e is UnauthorizedAccessException)
            {
                return Reject("路径无效或不可用。请检查本地文件后重试。");
            }
            if (incoming.Count == 0) return Reject("请先选择文件。");
            if (replacing) files[main] = incoming[0];
            else if (role == PackageRole.Main) files.Insert(0, incoming[0]);
            else files.AddRange(incoming);
            Changed(replacing ? main : role == PackageRole.Main ? 0 : files.Count - 1,
                replacing ? $"已替换列表中的主稿 #{main + 1}。原文件保留在本机。" : null);
            return true;
        }

        private void FileKeyDown(object sender, KeyEventArgs e)
        {
            if (active != null || listing.SelectedIndex < 0) return;
            if (Keyboard.Modifiers == ModifierKeys.None && e.Key == Key.Delete)
            {
                e.Handled = true;
                if (!e.IsRepeat) RemoveSelected();
                return;
            }
            if (Keyboard.Modifiers != ModifierKeys.Control) return;
            int digit = (int)e.Key - (int)Key.D1;
            if ((uint)digit >= Roles.Length) digit = (int)e.Key - (int)Key.NumPad1;
            if ((uint)digit >= Roles.Length) return;
            e.Handled = true;
            if (!e.IsRepeat) ChangeRole(listing.SelectedIndex, (PackageRole)digit);
        }

        private void RemoveSelected()
        {
            int index = listing.SelectedIndex;
            if (active != null || index < 0 || index >= files.Count) return;
            files.RemoveAt(index);
            Changed(Math.Min(index, files.Count - 1));
        }

        // File numbers are stable across a role correction, including promotion to main.
        // Swapping with the previous main preserves both inputs and is reversible.
        internal bool ChangeRole(int index, PackageRole role)
        {
            if (active != null || (uint)index >= files.Count || (uint)role >= Roles.Length) return false;
            var current = files[index];
            if (current.Role == role) return false;
            int main = files.FindIndex(f => f.Role == PackageRole.Main);
            string notice = $"已将 #{index + 1} 设为{Roles[(int)role]}。";
            if (role == PackageRole.Main && main >= 0)
            {
                files[main] = new PackageInput(current.Role, files[main].Path);
                notice += $"原主稿 #{main + 1} 已改为{Roles[(int)current.Role]}。";
            }
            files[index] = new PackageInput(role, current.Path);
            Changed(index, notice);
            return true;
        }

        private void UpdateSelection()
        {
            int index = listing.SelectedIndex;
            bool selected = active == null && index >= 0 && index < files.Count;
            remove.IsEnabled = rolePicker.IsEnabled = selected;
            if (!selected) return;
            int main = files.FindIndex(f => f.Role == PackageRole.Main);
            for (int i = 0; i < Roles.Length; ++i)
            {
                var command = (ComboBoxItem)rolePicker.Items[i + 1];
                command.IsEnabled = files[index].Role != (PackageRole)i;
                command.Content = i == (int)PackageRole.Main && main >= 0 && main != index
                    ? $"主稿（与 #{main + 1} 交换角色）" : Roles[i];
            }
        }

        private void Changed(int index, string notice = null)
        {
            bool restoreFocus = listing.IsKeyboardFocusWithin;
            ClearResults();
            listing.Items.Clear();
            for (int n = 0; n < files.Count; ++n)
            {
                var item = files[n];
                string name = $"{Roles[(int)item.Role]} #{n + 1}　{Path.GetFileName(item.Path)}";
                var row = new ListBoxItem { Content = new TextBlock { Text = name, TextTrimming = TextTrimming.CharacterEllipsis },
                    ToolTip = item.Path, HorizontalContentAlignment = HorizontalAlignment.Stretch };
                AutomationProperties.SetName(row, name);
                listing.Items.Add(row);
            }
            listing.SelectedIndex = index;
            if (index >= 0)
            {
                listing.ScrollIntoView(listing.SelectedItem);
                if (restoreFocus) ((ListBoxItem)listing.SelectedItem).Focus();
            }
            else if (restoreFocus) mainButton.Focus();
            bool hasMain = files.Any(f => f.Role == PackageRole.Main);
            mainButton.Content = hasMain ? "换主稿" : "＋主稿";
            mainButton.ToolTip = hasMain ? "选择新的主稿替换原主稿。要保留原主稿，请在列表中选择文件并更改角色。" :
                "添加一份已保存的主稿。";
            summary.Text = hasMain ? notice ?? $"已选 {files.Count} 个文件。选中列表中的文件可更改角色。" :
                files.Count == 0 ? (useFiles.IsChecked == true ? "请添加一份主稿，并按下方要求选择附件。" :
                    "请添加一份主稿，可选独立图注、补充材料和回复信。") :
                $"已选 {files.Count} 个文件，缺少主稿。请添加主稿或选中文件后按 Ctrl+1。";
            ShowPreview();
            UpdateActions();
        }

        private void UpdateActions()
        {
            bool idle = active == null;
            toolbar.IsEnabled = listing.IsEnabled = idle;
            UpdateSelection();
            choose.IsEnabled = idle;
            privacy.IsEnabled = idle;
            useMain.IsEnabled = idle;
            useFiles.IsEnabled = idle && requirements != null;
            useTerms.IsEnabled = idle && canCheckTerms;
            filter.IsEnabled = idle && report != null;
            clearFilter.IsEnabled = filter.IsEnabled && filter.Text.Length > 0;
            run.IsEnabled = idle && files.Any(f => f.Role == PackageRole.Main);
            run.Content = report == null ? "开始核对" : "重新核对";
            export.IsEnabled = pending.IsEnabled = idle && report != null;
            close.IsEnabled = idle || !active.IsCancellationRequested;
            close.Content = idle ? "关闭" : "取消";
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void BuildRuleTogglePanel(PluginSettings settings)
        {
            ruleCheckBoxes.Clear();
            ruleSearch.Clear();
            expandedBeforeSearch = null;
            btnClearRuleSearch.Visibility = Visibility.Collapsed;
            ruleSearchSummary.Visibility = Visibility.Collapsed;
            if (panelRuleToggles == null)
            {
                return;
            }

            panelRuleToggles.Children.Clear();
            AddRuleGroup("global", "全局设置", true, settings);

            foreach (DiagnosticModule module in DiagnosticModuleRegistry.AllModules)
            {
                if (module.ModuleType != "custom") AddRuleGroup(module.ModuleType, module.DisplayName, false, settings);
            }
        }

        private void RuleSearch_Changed(object sender, TextChangedEventArgs e)
        {
            if (panelRuleToggles == null || isLoadingSettings) return;
            string term = ruleSearch.Text.Trim();
            btnClearRuleSearch.Visibility = ruleSearch.Text.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
            if (term.Length != 0 && expandedBeforeSearch == null)
            {
                expandedBeforeSearch = new HashSet<Expander>();
                if (ruleGroup.IsExpanded) expandedBeforeSearch.Add(ruleGroup);
                foreach (Expander entry in panelRuleToggles.Children)
                    if (entry.IsExpanded) expandedBeforeSearch.Add(entry);
            }
            int found = 0;
            foreach (Expander group in panelRuleToggles.Children)
            {
                var rows = (StackPanel)group.Content;
                bool all = term.Length == 0 || group.Header.ToString().IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    (term == "科学排版" && DiagnosticModuleRegistry.IsScienceModule(group.Tag as string));
                int visible = 0;
                foreach (Border row in rows.Children)
                {
                    bool match = all || ((row.Tag as string) ?? "").IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0;
                    row.Visibility = match ? Visibility.Visible : Visibility.Collapsed;
                    if (match) visible++;
                }
                found += visible;
                group.Visibility = visible == 0 ? Visibility.Collapsed : Visibility.Visible;
                if (term.Length != 0) group.IsExpanded = visible > 0;
                else if (expandedBeforeSearch != null) group.IsExpanded = expandedBeforeSearch.Contains(group);
            }
            if (term.Length != 0) ruleGroup.IsExpanded = true;
            else if (expandedBeforeSearch != null)
            {
                ruleGroup.IsExpanded = expandedBeforeSearch.Contains(ruleGroup);
                expandedBeforeSearch = null;
            }
            ruleSearchSummary.Text = term.Length == 0 ? "" : found == 0 ? "未找到相符规则" : $"匹配 {found} 项";
            ruleSearchSummary.Visibility = term.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        }

        private void ClearRuleSearch_Click(object sender, RoutedEventArgs e)
        {
            ruleSearch.Clear();
            ruleSearch.Focus();
        }

        private void AddRuleGroup(string moduleType, string displayName, bool isExpanded, PluginSettings settings)
        {
            Expander expander = new Expander
            {
                Header = displayName,
                Tag = moduleType,
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(0, 0, 0, 8),
                IsExpanded = isExpanded
            };

            StackPanel ruleStack = new StackPanel
            {
                Margin = new Thickness(8, 8, 0, 2)
            };

            if (moduleType == "sub")
            {
                AddSubscriptOutputModeControls(ruleStack, settings);
            }

            foreach (DiagnosticRuleDefinition rule in DiagnosticRuleRegistry.GetRulesForModule(moduleType))
            {
                Border row = new Border
                {
                    BorderThickness = new Thickness(0),
                    CornerRadius = new CornerRadius(0),
                    Padding = new Thickness(1, 3, 1, 3),
                    Margin = new Thickness(0, 0, 0, 8)
                };
                StackPanel rowStack = new StackPanel();
                CheckBox checkBox = new CheckBox
                {
                    Content = new TextBlock { Text = rule.Title, TextWrapping = TextWrapping.Wrap },
                    Tag = rule.Key, DataContext = rule,
                    IsChecked = GetRuleEnabled(settings, rule),
                    FontSize = 12,
                    FontWeight = FontWeights.Normal,
                    ToolTip = rule.Description,
                    Margin = new Thickness(0, 0, 0, 4)
                };
                System.Windows.Automation.AutomationProperties.SetName(checkBox, rule.Title);
                ruleCheckBoxes.Add(checkBox);
                rowStack.Children.Add(checkBox);
                if (moduleType == "cleanup" || moduleType == "consistency")
                {
                    var description = new TextBlock { Text = rule.Description, TextWrapping = TextWrapping.Wrap,
                        FontSize = 11.5, FontWeight = FontWeights.Normal, Margin = new Thickness(18, 1, 0, 0) };
                    description.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                    rowStack.Children.Add(description);
                }
                row.Tag = rule.Title + " " + rule.Description + " " + rule.Key;
                row.Child = rowStack;
                ruleStack.Children.Add(row);
            }

            expander.Content = ruleStack;
            panelRuleToggles.Children.Add(expander);
        }

        private void AddSubscriptOutputModeControls(StackPanel ruleStack, PluginSettings settings)
        {
            Border row = new Border
            {
                BorderThickness = new Thickness(0),
                CornerRadius = new CornerRadius(0),
                Padding = new Thickness(1, 6, 1, 6),
                Margin = new Thickness(0, 0, 0, 8)
            };

            StackPanel stack = new StackPanel();
            TextBlock title = new TextBlock
            {
                Text = "正文角标输出方式",
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(0, 0, 0, 7)
            };

            radUseNativeSubscript = new RadioButton
            {
                GroupName = "SubscriptOutputMode",
                Content = "Word 原生角标",
                IsChecked = settings.UseNativeSubscript,
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(0, 0, 0, 5),
                ToolTip = "默认模式。正文保留普通数字字符，并通过 Word Font.Subscript 或 Font.Superscript 显示为角标，适合正式论文排版。"
            };

            TextBlock nativeDescription = new TextBlock
            {
                Text = "保留 WSe2、cm-3 等普通文本字符；修复时通过 Word 原生字体属性显示下标或上标。",
                FontSize = 11.5,
                TextWrapping = TextWrapping.Wrap,
                LineHeight = 15,
                Margin = new Thickness(22, 0, 0, 7)
            };

            radUseUnicodeSubscript = new RadioButton
            {
                GroupName = "SubscriptOutputMode",
                Content = "Unicode 角标字符",
                IsChecked = !settings.UseNativeSubscript,
                FontSize = 12,
                Margin = new Thickness(0, 0, 0, 5),
                ToolTip = "纯文本兼容模式。修复时直接输出 ¹、²、³、₂、₃ 等特殊 Unicode 角标字符。"
            };

            TextBlock unicodeDescription = new TextBlock
            {
                Text = "直接写入 Unicode 角标字符，仅建议在纯文本兼容或无法保留 Word 字体属性的场景中使用。",
                FontSize = 11.5,
                TextWrapping = TextWrapping.Wrap,
                LineHeight = 15,
                Margin = new Thickness(22, 0, 0, 0)
            };

            nativeDescription.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            unicodeDescription.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            stack.Children.Add(title);
            stack.Children.Add(radUseNativeSubscript);
            stack.Children.Add(nativeDescription);
            stack.Children.Add(radUseUnicodeSubscript);
            stack.Children.Add(unicodeDescription);
            row.Child = stack;
            row.Tag = "上下标 角标 Unicode Word 原生 输出方式";
            ruleStack.Children.Add(row);
        }

        private void SldCasingRatio_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
        {
            if (txtCasingRatioVal != null)
            {
                txtCasingRatioVal.Text = (int)sldCasingRatio.Value + "%";
            }
        }

        private void ExportSettings_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "JSON Files (*.json)|*.json",
                DefaultExt = "json",
                FileName = "manuscript_settings.json"
            };

            if (sfd.ShowDialog() == true)
            {
                try
                {
                    SettingsManager.WriteSettings(sfd.FileName, SettingsManager.CreateReadSnapshot());
                    ShowToast(HasSettingsDraft ? "已导出保存的设置，未包含本页草稿。" : "配置已导出。");
                }
                catch (Exception ex)
                {
                    ShowNotice("导出失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        internal bool TryImportSettings(string path)
        {
            if (!IsIdle) return false;
            var previous = SettingsManager.Current;
            var settings = SettingsManager.ReadImport(path, previous);
            int changed = SettingsManager.ChangedJournalSources(previous, settings);
            var warnings = new List<string>();
            if (HasSettingsDraft) warnings.Add("导入将替换尚未保存的高级设置。");
            if (changed > 0)
                warnings.Add($"整体导入会更改或移除 {changed} 个期刊已有的来源、版本或维护日期。建议先导出当前设置留存。");
            if (warnings.Count > 0 &&
                !ConfirmDiscard(string.Join(Environment.NewLine, warnings) + Environment.NewLine + "是否继续导入？", "导入设置"))
                return false;
            // Commit the same snapshot that was reviewed. Revision checks reject edits
            // from another pane or process made while the confirmation was open.
            if (!SettingsManager.TrySave(settings, out string saveError))
                throw new IOException("导入后的配置无法保存：" + saveError);
            settingsDraft = null;
            LoadSettingsToUI();
            return true;
        }

        private void ImportSettings_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog
            {
                Filter = "JSON Files (*.json)|*.json",
                DefaultExt = "json"
            };

            if (ofd.ShowDialog() == true)
            {
                try
                {
                    if (TryImportSettings(ofd.FileName)) ShowToast("配置已导入并应用。");
                }
                catch (Exception ex)
                {
                    ShowNotice("导入失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void RectColor_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            Border rect = sender as Border;
            if (rect == null) return;
            string key = rect.Tag as string;
            if (string.IsNullOrEmpty(key)) return;

            TextBox txt = FindName("txtColor" + char.ToUpperInvariant(key[0]) + key.Substring(1)) as TextBox;
            if (txt == null) return;

            using (var dialog = new System.Windows.Forms.ColorDialog())
            {
                try
                {
                    var color = (Color)ColorConverter.ConvertFromString(txt.Text);
                    dialog.Color = System.Drawing.Color.FromArgb(color.R, color.G, color.B);
                }
                catch { }
                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    string hex = string.Format("#{0:X2}{1:X2}{2:X2}", dialog.Color.R, dialog.Color.G, dialog.Color.B);
                    txt.Text = hex;
                    rect.Background = new SolidColorBrush(Color.FromRgb(dialog.Color.R, dialog.Color.G, dialog.Color.B));
                }
            }
        }

        private void ColorTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            TextBox txt = sender as TextBox;
            if (txt == null) return;
            string key = txt.Tag as string;
            if (string.IsNullOrEmpty(key)) return;

            var chip = FindName("rectColor" + char.ToUpperInvariant(key[0]) + key.Substring(1)) as Border;
            SetColorPreview(chip, txt.Text);
        }

        private static void SetColorPreview(Border border, string hex)
        {
            if (border == null || string.IsNullOrEmpty(hex)) return;
            if (hex.Length == 6) hex = "#" + hex;
            if (hex.Length != 7 || hex[0] != '#') return;
            for (int i = 1; i < hex.Length; ++i)
                if (!Uri.IsHexDigit(hex[i])) return;
            border.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
        }
    }
}

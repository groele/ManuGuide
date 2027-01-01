using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private ManuscriptInsights.FigureSlot selectedFigureSlot;

        private readonly List<(Button Chip, ManuscriptInsights.FigureSlot Slot)> figureBoardChips =
            new List<(Button, ManuscriptInsights.FigureSlot)>();

        internal void DisplayFiguresForTest(ManuscriptInsights report)
        {
            var view = new InsightView { Snapshot = null, Report = report, Caption = "测试视图" };
            figuresView = view;
            PresentInsights(true, view, null);
        }

        private void RenderFigureBoard(ManuscriptInsights data)
        {
            figuresBoardRows.Children.Clear();
            figureBoardChips.Clear();
            selectedFigureSlot = null;

            if (data.FigureBoards.Count == 0)
            {
                figuresBoardExpander.Visibility = Visibility.Collapsed;
                figuresSlotDetail.Visibility = Visibility.Collapsed;
                return;
            }

            figuresBoardExpander.Visibility = Visibility.Visible;
            int alerts = data.BoardMissingCount + data.SubfigureIssueCount;
            figuresBoardExpander.Header = $"编号与子图看板 · {data.FigureBoards.Count} 系列" +
                (alerts > 0 ? $" · {alerts} 处异常" : "");

            // Auto-select the highest-severity slot so reviewers see key issues immediately.
            foreach (var b in data.FigureBoards)
            {
                var firstMissing = b.Slots.FirstOrDefault(s => s.Status == ManuscriptInsights.FigureSlotStatus.Missing);
                if (firstMissing != null) { selectedFigureSlot = firstMissing; break; }
            }
            if (selectedFigureSlot == null)
            {
                foreach (var b in data.FigureBoards)
                {
                    var firstWarn = b.Slots.FirstOrDefault(s => s.Status == ManuscriptInsights.FigureSlotStatus.Warning);
                    if (firstWarn != null) { selectedFigureSlot = firstWarn; break; }
                }
            }

            const int maxChipsPerSeries = 48;
            foreach (var board in data.FigureBoards)
            {
                figuresBoardRows.Children.Add(CreateSeriesBoardCard(board, maxChipsPerSeries));
            }

            UpdateFigureBoardChipStyles();
            RenderSelectedFigureSlot(selectedFigureSlot);
        }

        private Border CreateSeriesBoardCard(ManuscriptInsights.FigureSeriesBoard board, int maxChipsPerSeries)
        {
            var card = new Border
            {
                CornerRadius = new CornerRadius(5),
                BorderThickness = new Thickness(1),
                Padding = new Thickness(9, 7, 9, 5),
                Margin = new Thickness(0, 0, 0, 6)
            };
            card.SetResourceReference(Border.BackgroundProperty, "PaneSurface");
            card.SetResourceReference(Border.BorderBrushProperty, "PaneLine");

            var stack = new StackPanel();
            var header = new DockPanel { Margin = new Thickness(0, 0, 0, 5) };
            var meta = new TextBlock { FontSize = 11, VerticalAlignment = VerticalAlignment.Center };
            if (board.GapCount > 0)
            {
                meta.Text = $"题注 {board.CaptionCount} · 引用 {board.CitedCount} · 缺/重 {board.GapCount}";
                meta.SetResourceReference(TextBlock.ForegroundProperty, "PanePriority");
            }
            else if (board.SubfigureIssueCount > 0)
            {
                meta.Text = $"题注 {board.CaptionCount} · 引用 {board.CitedCount} · 子图异常 {board.SubfigureIssueCount}";
                meta.SetResourceReference(TextBlock.ForegroundProperty, "PaneWarning");
            }
            else
            {
                meta.Text = $"题注 {board.CaptionCount} · 引用 {board.CitedCount}";
                meta.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            }
            DockPanel.SetDock(meta, Dock.Right);
            header.Children.Add(meta);
            var title = new TextBlock
            {
                Text = board.SeriesName,
                FontSize = 12.5,
                FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center
            };
            title.SetResourceReference(TextBlock.ForegroundProperty, "PaneText");
            header.Children.Add(title);
            stack.Children.Add(header);

            var wrap = new WrapPanel();
            int shown = Math.Min(board.Slots.Count, maxChipsPerSeries);
            for (int i = 0; i < shown; i++)
            {
                var slot = board.Slots[i];
                var chip = CreateSlotChipButton(slot);
                wrap.Children.Add(chip);
                figureBoardChips.Add((chip, slot));
            }
            if (board.Slots.Count > maxChipsPerSeries)
            {
                var more = new TextBlock
                {
                    Text = $"+{board.Slots.Count - maxChipsPerSeries} 项",
                    FontSize = 11,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(2, 0, 0, 5)
                };
                more.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                wrap.Children.Add(more);
            }

            stack.Children.Add(wrap);
            card.Child = stack;
            return card;
        }

        private Button CreateSlotChipButton(ManuscriptInsights.FigureSlot slot)
        {
            string text = string.IsNullOrEmpty(slot.BadgeText)
                ? slot.DisplayLabel
                : slot.DisplayLabel + " " + slot.BadgeText;
            if (string.IsNullOrEmpty(slot.BadgeText) && slot.Subfigures != null && slot.Subfigures.Entries.Count > 0)
            {
                text += $" ({slot.Subfigures.Entries.First().Label}–{slot.Subfigures.Entries.Last().Label})";
            }

            var chip = new Button
            {
                Content = text,
                FontSize = 11.5,
                MinWidth = 34,
                Padding = new Thickness(7, 3, 7, 3),
                Margin = new Thickness(0, 0, 5, 5),
                ToolTip = slot.FullLabel + "：" + slot.SummaryLine
            };
            AutomationProperties.SetName(chip, slot.FullLabel + " " + slot.SummaryLine);
            chip.Click += (s, e) =>
            {
                selectedFigureSlot = slot;
                UpdateFigureBoardChipStyles();
                RenderSelectedFigureSlot(slot);
            };
            return chip;
        }

        private void UpdateFigureBoardChipStyles()
        {
            foreach (var (chip, slot) in figureBoardChips)
            {
                bool selected = ReferenceEquals(slot, selectedFigureSlot);
                string fgKey = slot.Status == ManuscriptInsights.FigureSlotStatus.Missing
                    ? "PanePriority"
                    : slot.Status == ManuscriptInsights.FigureSlotStatus.Warning
                        ? "PaneWarning"
                        : "PaneSuccess";
                chip.SetResourceReference(Control.ForegroundProperty, fgKey);
                chip.SetResourceReference(Control.BackgroundProperty, selected ? "PaneSelection" : "PaneQuiet");
                chip.SetResourceReference(Control.BorderBrushProperty, selected ? "PaneAccent" : fgKey);
                chip.BorderThickness = new Thickness(selected ? 1.6 : 1);
                chip.FontWeight = selected ? FontWeights.SemiBold : FontWeights.Normal;
            }
        }

        private void RenderSelectedFigureSlot(ManuscriptInsights.FigureSlot slot)
        {
            if (slot == null)
            {
                figuresSlotDetail.Visibility = Visibility.Collapsed;
                return;
            }

            figuresSlotDetail.Visibility = Visibility.Visible;
            string statusTag = string.IsNullOrEmpty(slot.BadgeText) ? "完整" : slot.BadgeText;
            figuresSlotTitle.Text = $"{slot.FullLabel} · {statusTag}";
            string titleColor = slot.Status == ManuscriptInsights.FigureSlotStatus.Missing
                ? "PanePriority"
                : slot.Status == ManuscriptInsights.FigureSlotStatus.Warning
                    ? "PaneWarning"
                    : "PaneSuccess";
            figuresSlotTitle.SetResourceReference(TextBlock.ForegroundProperty, titleColor);
            figuresSlotSummary.Text = slot.SummaryLine;

            figuresSlotPanels.Children.Clear();
            if (slot.Subfigures != null && slot.Subfigures.Entries.Count > 0)
            {
                figuresSlotPanelsHost.Visibility = Visibility.Visible;
                foreach (var entry in slot.Subfigures.Entries)
                {
                    string mark = entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Complete
                        ? ""
                        : entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Uncited
                            ? " 未引"
                            : " 缺";
                    string colorKey = entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Complete
                        ? "PaneSuccess"
                        : entry.Status == Manuscript_guide.Scanners.ManuscriptConsistencyScanner.PanelStatus.Uncited
                            ? "PaneWarning"
                            : "PanePriority";

                    bool canJump = slot.SubfigureTargets.TryGetValue(entry.Label, out string panelTarget) &&
                        !string.IsNullOrEmpty(panelTarget);
                    var pChip = new Button
                    {
                        Content = $"({entry.Label}){mark}",
                        FontSize = 11.5,
                        Padding = new Thickness(7, 2, 7, 2),
                        Margin = new Thickness(0, 0, 5, 4),
                        IsEnabled = canJump,
                        ToolTip = entry.Reason + (canJump ? " 点击定位正文引用。" : string.Empty)
                    };
                    pChip.SetResourceReference(Control.ForegroundProperty, colorKey);
                    pChip.SetResourceReference(Control.BorderBrushProperty, colorKey);
                    if (canJump)
                    {
                        string target = panelTarget;
                        pChip.Click += (s, e) =>
                        {
                            if (!TryLocateInsight(true, target))
                                ShowToast("子图引用位置已变化或无法唯一定位，请重新核对。");
                        };
                    }
                    figuresSlotPanels.Children.Add(pChip);
                }
            }
            else
            {
                figuresSlotPanelsHost.Visibility = Visibility.Collapsed;
            }

            bool hasCite = !string.IsNullOrEmpty(slot.CitationTarget);
            bool hasCap = !string.IsNullOrEmpty(slot.CaptionTarget);
            btnSlotJumpCite.Visibility = hasCite ? Visibility.Visible : Visibility.Collapsed;
            btnSlotJumpCite.IsEnabled = hasCite;
            btnSlotJumpCaption.Visibility = hasCap ? Visibility.Visible : Visibility.Collapsed;
            btnSlotJumpCaption.IsEnabled = hasCap;
            figuresSlotActions.Visibility = (hasCite || hasCap) ? Visibility.Visible : Visibility.Collapsed;
        }

        private void CloseFigureSlotDetail_Click(object sender, RoutedEventArgs e)
        {
            selectedFigureSlot = null;
            UpdateFigureBoardChipStyles();
            figuresSlotDetail.Visibility = Visibility.Collapsed;
        }

        private void FigureSlotJump_Click(object sender, RoutedEventArgs e)
        {
            if (selectedFigureSlot == null) return;
            string which = (sender as Button)?.Tag as string;
            string target = which == "caption" ? selectedFigureSlot.CaptionTarget : selectedFigureSlot.CitationTarget;
            if (string.IsNullOrEmpty(target) || !TryLocateInsight(true, target))
                ShowToast("目标位置已变化或无法唯一定位，请重新核对。");
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunPackageDialogUsabilityTests()
        {
            RunBackupTest("Package role corrections swap the main file, keep file numbers and invalidate private output", root =>
            {
                var dialog = new PackageAuditDialog();
                var list = dialog.Children.OfType<ListBox>().Single();
                var toolbar = dialog.Children.OfType<WrapPanel>().Single();
                var roles = toolbar.Children.OfType<ComboBox>().Single();
                var footer = dialog.Children.OfType<StackPanel>().Single().Children.OfType<Button>().ToArray();
                var hints = dialog.Children.OfType<Expander>().Single();
                var filter = dialog.Children.OfType<DockPanel>().SelectMany(d => d.Children.OfType<TextBox>()).Single();
                var status = dialog.Children.OfType<DockPanel>().SelectMany(d => d.Children.OfType<TextBlock>())
                    .Single(t => t.FontWeight == FontWeights.SemiBold);
                string Name(int i) => AutomationProperties.GetName((ListBoxItem)list.Items[i]);
                var a = PackageText(root, PackageRole.Main, "Introduction");
                var b = PackageText(root, PackageRole.Supplement, "Supplement");
                CheckBackup(!footer[0].IsEnabled && !roles.IsEnabled && dialog.Add(a.Role, new[] { a.Path }) &&
                    dialog.Add(b.Role, new[] { b.Path }), "initial role state");
                dialog.ShowResult(new PackageResult(2, 2, new List<PackageFinding> {
                    new PackageFinding("Review", "交稿核验", "核对图表", "PRIVATE") }));
                filter.Text = "PRIVATE";
                hints.IsExpanded = true;
                CheckBackup(!dialog.ChangeRole(1, b.Role) && hints.IsExpanded && footer[1].IsEnabled,
                    "no-op correction cleared existing results");
                roles.SelectedIndex = 1;
                CheckBackup(Name(0).Contains("补充材料 #1") && Name(0).Contains(Path.GetFileName(a.Path)) &&
                    Name(1).Contains("主稿 #2") && Name(1).Contains(Path.GetFileName(b.Path)) &&
                    status.Text.Contains("原主稿 #1") && list.SelectedIndex == 1 && list.Items.Count == 2 &&
                    !hints.IsExpanded && hints.Visibility == Visibility.Collapsed && filter.Text == "" &&
                    footer[0].IsEnabled && !footer[1].IsEnabled && roles.SelectedIndex == 0, "unsafe role swap or stale report");
                CheckBackup(dialog.ChangeRole(1, PackageRole.Captions) && !footer[0].IsEnabled &&
                    status.Text.Contains("缺少主稿") && dialog.ChangeRole(0, PackageRole.Main) && footer[0].IsEnabled,
                    "lost missing-main guard");
                var remove = toolbar.Children.OfType<Button>().Single(button => AutomationProperties.GetAcceleratorKey(button) == "Delete");
                remove.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(list.Items.Count == 1 && Name(0).Contains("独立图注 #1") && !footer[0].IsEnabled &&
                    !dialog.ChangeRole(1, PackageRole.Main) && !dialog.ChangeRole(0, (PackageRole)100), "remove or invalid correction failed");
                return Task.CompletedTask;
            });

            RunBackupTest("Package additions are atomic on duplicates, malformed paths, overflow and a full main replacement", root =>
            {
                var dialog = new PackageAuditDialog();
                var list = dialog.Children.OfType<ListBox>().Single();
                var status = dialog.Children.OfType<DockPanel>().SelectMany(d => d.Children.OfType<TextBlock>())
                    .Single(t => t.FontWeight == FontWeights.SemiBold);
                string PathFor(int i) => Path.Combine(root, "test-" + i + ".txt");
                CheckBackup(dialog.Add(PackageRole.Main, new[] { PathFor(0) }) &&
                    !dialog.Add(PackageRole.Supplement, new[] { PathFor(1), PathFor(0).ToUpperInvariant() }) &&
                    status.Text.Contains("已选过") && list.Items.Count == 1, "partial duplicate batch");
                CheckBackup(!dialog.Add(PackageRole.Captions, new[] { PathFor(1), "bad\0path" }) &&
                    !dialog.Add(PackageRole.Main, new[] { PathFor(2), PathFor(3) }) &&
                    !dialog.Add(PackageRole.Main, new[] { Path.Combine(root, "draft.pdf") }) &&
                    list.Items.Count == 1, "unusable input changed the files");
                CheckBackup(!dialog.Add(PackageRole.Response, Enumerable.Range(1, PackageAudit.MaxFiles).Select(PathFor)) &&
                    list.Items.Count == 1 && status.Text.Contains("最多") &&
                    dialog.Add(PackageRole.Response, Enumerable.Range(1, PackageAudit.MaxFiles - 1).Select(PathFor)) &&
                    dialog.Add(PackageRole.Main, new[] { PathFor(25) }) && list.Items.Count == PackageAudit.MaxFiles &&
                    AutomationProperties.GetName((ListBoxItem)list.Items[0]).Contains("test-25.txt"), "capacity or replacement");
                return Task.CompletedTask;
            });

            RunBackupTest("Package dialog keeps commands and filtered evidence accessible at narrow widths", root =>
            {
                var dialog = new PackageAuditDialog();
                var main = PackageText(root, PackageRole.Main, "Scanning electron microscopy (SEM) was used.");
                var supplement = PackageText(root, PackageRole.Supplement, "Surface enhanced microscopy (SEM) was used.");
                var inputs = new[] { main, supplement };
                foreach (var input in inputs) CheckBackup(dialog.Add(input.Role, new[] { input.Path }), "cannot add fixture");
                var report = PackageAudit.Run(inputs, CancellationToken.None);
                dialog.ShowResult(report);
                var scope = dialog.Children.OfType<TextBlock>().Single();
                var section = dialog.Children.OfType<Expander>().Single();
                var results = dialog.Children.OfType<TextBox>().Single();
                var toolbar = dialog.Children.OfType<WrapPanel>().Single();
                section.IsExpanded = true;
                CheckBackup(report.EvidenceSummary.Length > 0 && scope.Text == report.EvidenceSummary &&
                    !scope.Text.Contains("SECRET") && section.Visibility == Visibility.Visible, "missing anonymous evidence or hints");
                foreach (var size in new[] { new Size(464, 461), new Size(480, 520), new Size(550, 565), new Size(694, 620) })
                {
                    dialog.Measure(size);
                    dialog.Arrange(new Rect(size));
                    dialog.UpdateLayout();
                    CheckBackup(dialog.DesiredSize.Width <= size.Width && results.ActualHeight >= 40 &&
                        toolbar.Children.OfType<FrameworkElement>().All(item => item.ActualWidth > 0 &&
                            item.TranslatePoint(new Point(0, 0), toolbar).Y <= 1 &&
                            item.TranslatePoint(new Point(item.ActualWidth, 0), toolbar).X <= toolbar.ActualWidth + 1),
                        "role controls or results clipped at width " + size.Width);
                }
                CheckBackup(dialog.ChangeRole(1, PackageRole.Response) && scope.Text != report.EvidenceSummary,
                    "evidence survived role change");
                return Task.CompletedTask;
            });

            RunBackupTest("Package cancellation blocks edits and a changed filtered report cannot be exported silently", async root =>
            {
                var dialog = new PackageAuditDialog();
                var main = PackageText(root, PackageRole.Main, "Introduction\nMethods\nA clean submission.");
                var destination = Path.Combine(root, "report.html");
                CheckBackup(dialog.Add(main.Role, new[] { main.Path }), "cannot add fixture");
                var footer = dialog.Children.OfType<StackPanel>().Single().Children.OfType<Button>().ToArray();
                var filter = dialog.Children.OfType<DockPanel>().SelectMany(d => d.Children.OfType<TextBox>()).Single();
                var results = dialog.Children.OfType<TextBox>().Single();
                var request = dialog.AuditAsync(null);
                CheckBackup(!footer[0].IsEnabled && !dialog.ChangeRole(0, PackageRole.Response) &&
                    !dialog.Add(PackageRole.Response, new[] { Path.Combine(root, "another.txt") }), "modified live input");
                footer[2].RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                await request;
                CheckBackup(footer[0].IsEnabled && !footer[1].IsEnabled && results.Text.Length == 0, "cancel retained output");
                await dialog.AuditAsync(null);
                filter.Text = "unmatched-query";
                File.WriteAllText(main.Path, "Introduction\n错误!未定义书签。\nMethods\nA revised submission.");
                await dialog.AuditAsync(destination);
                CheckBackup(!File.Exists(destination) && filter.Text == "" && results.Text.Contains("交叉引用报错") &&
                    footer[1].IsEnabled, "stale filtered findings were hidden or exported");
                await dialog.AuditAsync(destination);
                CheckBackup(File.Exists(destination) && !File.ReadAllText(destination).Contains("SECRET"),
                    "verified re-export failed or leaked the path");
            });
        }
    }
}

using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunComparisonPart2Tests()
        {
            var ct = CancellationToken.None;

            RunBackupTest("Long paragraph search reaches a boundary-spanning match, flips numbering and rejects stale work", async root =>
            {
                var row = new ComparisonRow(2, "原文", 4, new string('甲', 2999) + "😀图谱" + new string('乙', 72000));
                var model = new ManuscriptComparison("", new System.Collections.Generic.List<ComparisonRow> { row });
                var view = new ComparisonView(model, "旧", "新");
                view.HandleKey(System.Windows.Input.Key.F, ModifierKeys.Control);
                view.Query.Text = "乙";
                var abandoned = view.SearchPending;
                view.Query.Text = "😀图谱";
                await Task.WhenAll(abandoned, view.SearchPending);
                CheckBackup(view.CurrentHit?.Start == 2999 && view.MatchCount.Text.Contains("1 / 1"), "stale worker result");
                var cells = new ComparisonCells();
                cells.SetValue(ComparisonCells.RowProperty, row);
                cells.SetValue(ComparisonCells.MarkerProperty, new ComparisonMarker { Hit = view.CurrentHit, Reversed = true });
                var panel = (DockPanel)cells.Child;
                var label = (TextBlock)((StackPanel)panel.Children[0]).Children[1];
                var pair = (Grid)((Decorator)panel.Children[1]).Child;
                var cell = (DockPanel)((Border)pair.Children[0]).Child;
                var text = (TextBlock)cell.Children[1];
                // Detached WPF TextBlocks can defer their Text property until layout.
                // Inspect the actual rendered runs, including the applied emphasis.
                string Runs(TextBlock block) => string.Concat(block.Inlines.OfType<System.Windows.Documents.Run>().Select(r => r.Text));
                CheckBackup(label.Text.Contains("2 / 26"), "surrogate at section boundary opened the wrong page");
                CheckBackup(((TextBlock)cell.Children[0]).Text == "− 4", "swapped source paragraph number");
                CheckBackup(Runs(text).StartsWith("😀图谱", StringComparison.Ordinal), "swapped section text was clipped");
                CheckBackup(text.Inlines.OfType<System.Windows.Documents.Run>().Any(r =>
                    r.FontWeight == FontWeights.Bold && r.Text.Contains("图谱")), "missing active hit emphasis");
                var across = new ComparisonRow(1, new string('x', 2998) + "middle" + new string('y', 80), 0, null);
                cells.SetValue(ComparisonCells.RowProperty, across);
                cells.SetValue(ComparisonCells.MarkerProperty, new ComparisonMarker {
                    Hit = new ComparisonHit { Row = across, Left = true, Start = 2998, End = 3004 } });
                panel = (DockPanel)cells.Child;
                string Visible()
                {
                    var g = (Grid)((Decorator)panel.Children[1]).Child;
                    return Runs((TextBlock)((DockPanel)((Border)g.Children[0]).Child).Children[1]);
                }
                string first = Visible();
                ((Button)((StackPanel)panel.Children[0]).Children[2]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(first.EndsWith("middle", StringComparison.Ordinal) && first + Visible() == across.Left,
                    "cross-page match was clipped or duplicated");
            });

            RunBackupTest("Compare two arbitrary disk manuscripts without creating a Git history or requiring the active document", async root =>
            {
                string first = VersionDoc(root,"初稿","Original");
                string second = VersionDoc(root,"终稿","Final");
                var bytes = File.ReadAllBytes(first);
                var store = new ManuscriptVersionStore(first,Path.Combine(root,"unused"));
                var panel = new ManuscriptVersionDialog(first, () => false, store);
                await panel.CompareSavedFilesAsync(first,second);
                var text = ((TextBox)panel.FindName("VersionPreview")).Text;
                CheckBackup(text.Contains("Original") && text.Contains("Final") && text.Contains("初稿") && text.Contains("终稿") &&
                    !Directory.Exists(store.Repository) && bytes.SequenceEqual(File.ReadAllBytes(first)), "disconnected comparison");
                VersionDenied(() => ManuscriptVersionStore.CompareFiles(first, first, ct));
                string sameA = VersionDoc(Directory.CreateDirectory(Path.Combine(root,"A","稿件")).FullName,"正文","Left");
                string sameB = VersionDoc(Directory.CreateDirectory(Path.Combine(root,"B","稿件")).FullName,"正文","Right");
                await panel.CompareSavedFilesAsync(sameA,sameB);
                text = ((TextBox)panel.FindName("VersionPreview")).Text;
                CheckBackup(text.Contains(sameA) && text.Contains(sameB), "ambiguous source captions");
            });

            RunBackupTest("A fork starts at the chosen ancestor, never inherits the cloud profile or overwrites a hidden history", root =>
            {
                string home = Path.Combine(root,"versions");
                string src = VersionDoc(root,"原稿","A");
                var store = new ManuscriptVersionStore(src, home);
                var a = store.Commit("A",ct);
                var bytes = File.ReadAllBytes(src);
                store.SaveProfile(new VersionProfile(VersionMode.Folder,root,"alpha"));
                VersionDoc(root,"原稿","B");
                var b = store.Commit("B",ct);
                string path = Path.Combine(root,"另起一稿.docx");
                VersionDenied(()=>store.ContinueAt(b.Id,src,ct));
                try { store.ContinueAt(b.Id,path,new CancellationToken(true)); throw new Exception("cancel"); }
                catch (OperationCanceledException) { }
                var fork = new ManuscriptVersionStore(path,home);
                CheckBackup(!File.Exists(path)&&!Directory.Exists(fork.Repository),"cancelled copy persisted");
                fork.SaveProfile(new VersionProfile(VersionMode.Folder,root,"x"));
                VersionDenied(()=>store.ContinueAt(a.Id,path,ct));
                fork.SaveProfile(new VersionProfile(VersionMode.Local,"",""));
                store.ContinueAt(a.Id,path,ct);
                CheckBackup(fork.History(ct).Single().Id == a.Id && fork.LoadProfile().Mode == VersionMode.Local &&
                    bytes.SequenceEqual(File.ReadAllBytes(path)) && store.Head(ct) == b.Id,"fork tip or source changed");
                File.Move(path,path+".bak");
                VersionDenied(()=>store.ContinueAt(b.Id,path,ct));
                CheckBackup(!File.Exists(path) && fork.Head(ct)==a.Id,"lost history replaced");
                return Task.CompletedTask;
            });
        }
    }
}

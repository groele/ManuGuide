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
        private static void RunComparisonTests()
        {
            var ct = CancellationToken.None;
            Run("Side by side reconstructs both manuscripts, distinguishes gaps and blank paragraphs, and retains all changes", () =>
            {
                var random = new Random(326);
                Func<string[]> sample = () => Enumerable.Range(0, random.Next(1, 35))
                    .Select(i => random.Next(6) == 0 ? "" : "段" + random.Next(7)).ToArray();
                for (int n = 0; n < 300; n++)
                {
                    var a = sample(); var b = sample();
                    var result = ManuscriptVersionDiff.Detailed(string.Join("\r",a)+"\r",string.Join("\r",b)+"\r",ct);
                    var left = result.Rows.Where(r => r.Left != null).ToArray();
                    var right = result.Rows.Where(r => r.Right != null).ToArray();
                    AssertTrue(result.Complete && left.Select(r=>r.Left).SequenceEqual(a) && right.Select(r=>r.Right).SequenceEqual(b)
                        && left.Select(r=>r.LeftNumber).SequenceEqual(Enumerable.Range(1,a.Length))
                        && right.Select(r=>r.RightNumber).SequenceEqual(Enumerable.Range(1,b.Length))
                        && result.Changes.All(r=>r.Changed && r.Left!=r.Right), "misaligned version " + n);
                }
                var many = ManuscriptVersionDiff.Detailed("", string.Concat(Enumerable.Repeat("新增内容\r", 15000)), ct);
                AssertTrue(many.Summary.Contains("仅显示前 80 条") && many.Changes.Count == 15000 &&
                    many.Changes.Last().RightNumber == 15000 && many.Changes.Last().Left == null, "summary clipped the main view");
                var incomplete = ManuscriptVersionDiff.Detailed(new string('a',2000001),"",ct);
                AssertTrue(!incomplete.Complete && !incomplete.Changes.Any(), "invented an alignment");
            });
            Run("Side by side separates independent edits and preserves combining characters and astral symbols", () =>
            {
                var row = new ComparisonRow(1,"T = 20 K，图 1a 😀",1,"T = 27 K，图 1b 😁");
                row.Highlights(out var a, out var b);
                AssertTrue(a.Count == 3 && b.Count == 3 && row.Left.Substring(a[2].Start,a[2].End-a[2].Start)=="😀" &&
                    row.Right.Substring(b[0].Start,b[0].End-b[0].Start)=="27","character diff");
                row = new ComparisonRow(1,"T = 250.2 K，12 例",1,"T = 295.2 K，18 例");
                row.Highlights(out a, out b);
                AssertTrue(a.Count == 2 && b.Count == 2 && row.Left.Substring(a[0].Start,a[0].End-a[0].Start) == "250.2"
                    && row.Right.Substring(b[0].Start,b[0].End-b[0].Start) == "295.2", "measurement fragment");
                row = new ComparisonRow(1,"e\u0301",1,"e\u0302");
                row.Highlights(out a, out b);
                AssertTrue(a.Single().Start==0 && b.Single().End==2,"splitting an accent");
                row = new ComparisonRow(1, new string('a',500000),1,new string('c',500000));
                row.Highlights(out a, out b);
                AssertTrue(a.Single().End==500000 && b.Single().End==500000,"long rewrite");
            });
            RunBackupTest("Compare both checkpoints in a single native view with previous, next, filtering and a narrow layout", root =>
            {
                string a = "层状薄膜的光学响应\r摘要\r我们在 250 K 下测量了 12 个样品的偏振光谱。\r" +
                    "实验方法\r测量前，样品在氮气环境中静置 15 分钟。\r本节参数有待核实。\r" +
                    "结果与讨论\r图 2a 给出了代表性样品的光谱。\r对照组未观察到明显的峰位变化。\r结论";
                string b = "层状薄膜的光学响应\r摘要\r我们在 295 K 下测量了 18 个样品的偏振光谱。\r" +
                    "实验方法\r测量前，样品在氮气环境中静置 15 分钟。\r" +
                    "结果与讨论\r图 2b 给出了代表性样品的偏振光谱。\r对照组未观察到明显的峰位变化。\r" +
                    "重复测量的原始数据见补充图 S3。\r结论";
                var comparison = ManuscriptVersionDiff.Detailed(a,b,ct);
                var view = new ComparisonView(comparison,"首次投稿  ·  4c62e1df", "返修第二稿  ·  b5a93c86");
                view.Body.SelectedItem = comparison.Changes[0];
                RenderProfileElement(view, 1040, 648, "comparison-form");
                CheckBackup(comparison.Changes.Count == 4 && view.Body.Items.Count == 11 &&
                    view.Body.ItemContainerGenerator.ContainerFromIndex(0) != null, "no pairs");
                void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Click(view.Next);
                CheckBackup(view.Body.SelectedItem == comparison.Changes[1], "next");
                view.Filter.IsChecked = true;
                view.Filter.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                RenderProfileElement(view, 640, 440, "comparison-narrow");
                CheckBackup(view.Body.Items.Count == 4 && view.Body.SelectedItem == comparison.Changes[1] &&
                    view.Body.ActualWidth <= 640 && view.Body.ActualHeight > 240, "filter changed focus or clipped content");
                Click(view.Previous); Click(view.Previous);
                CheckBackup(view.Body.SelectedItem == comparison.Changes.Last(),"wrap backwards");
                var same = new ComparisonView(ManuscriptVersionDiff.Detailed(a,a,ct),"原稿","对照稿");
                CheckBackup(!same.Next.IsEnabled && !same.Filter.IsEnabled && same.Body.Items.Count==10, "unchanged view");
                var huge = new string('x', 2999) + "😀" + new string('y',90000);
                var longText = new ComparisonCells();
                longText.SetValue(ComparisonCells.RowProperty, new ComparisonRow(1, huge+"a", 1, huge+"b"));
                var longPanel = (DockPanel)longText.Child;
                var nav = (StackPanel)longPanel.Children[0];
                CheckBackup(((TextBlock)nav.Children[1]).Text.Contains("32 / 32"),"long paragraph did not focus near the change");
                Click((Button)nav.Children[0]);
                CheckBackup(((TextBlock)nav.Children[1]).Text.Contains("31 / 32"),"long paragraph did not navigate");
                return Task.CompletedTask;
            });
            Run("Comparison search indexes individual occurrences, preserves source positions and cancels dense queries", () =>
            {
                var model = ManuscriptVersionDiff.Detailed(new string('x', 16382) + "aFM" + new string('z', 132000),
                    "AFM afm AFM" + new string('z', 130000), ct);
                var both = new ComparisonSearch(model.Rows, "AfM", false, ct);
                AssertTrue(both.Count == 4 && both.At(0).Left && both.At(0).Start == 16382 && both.At(3).Start == 8,
                    "lost a hit across the 16 KiB search seam or a repeated occurrence");
                var reversed = new ComparisonSearch(model.Rows, "AfM", true, ct);
                AssertTrue(reversed.Locate(both.At(0)) == 3 && reversed.Locate(both.At(2)) == 1,
                    "lost the source position after reversing reading order");
                var dense = new ComparisonSearch(model.Rows, "Z", false, ct);
                AssertTrue(dense.Count == 262000 && dense.At(131999).Start == 16385 + 131999 &&
                    !dense.At(132000).Left && dense.Locate(dense.At(261999)) == 261999, "dense hit indexing");
                try { new ComparisonSearch(model.Rows, "z", false, new CancellationToken(true)); throw new Exception("not cancelled"); }
                catch (OperationCanceledException) { }
            });
            RunBackupTest("Find and swap preserve source paragraph, filter scope, reading order, keyboard navigation and compact controls", root =>
            {
                const string first = "层状薄膜的光学响应\r摘要\r我们在 250 K 下测量了 12 个样品的偏振光谱。\r实验方法\r" +
                    "测量前，样品在氮气环境中静置 15 分钟。\r本节参数有待核实。\r结果与讨论\r图 2a 给出了代表性样品的光谱。\r" +
                    "对照组未观察到明显的峰位变化。\r结论";
                const string second = "层状薄膜的光学响应\r摘要\r我们在 295 K 下测量了 18 个样品的偏振光谱。\r实验方法\r" +
                    "测量前，样品在氮气环境中静置 15 分钟。\r结果与讨论\r图 2b 给出了代表性样品的偏振光谱。\r" +
                    "对照组未观察到明显的峰位变化。\r重复测量的原始数据见补充图 S3。\r结论";
                var data = ManuscriptVersionDiff.Detailed(first, second, ct);
                var view = new ComparisonView(data, "首次投稿  ·  4c62e1df", "返修第二稿  ·  b5a93c86");
                void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(view.HandleKey(System.Windows.Input.Key.F, ModifierKeys.Control), "Ctrl+F ignored");
                view.Query.Text = "光谱";
                Click(view.FindNext);
                CheckBackup(view.MatchCount.Text.Contains("2 / 4") && view.MatchCount.Text.Contains("右栏") &&
                    view.CurrentHit.Row.RightNumber == 3 && !view.CurrentHit.Left, "cross-pane search");
                RenderProfileElement(view, 1040, 648, "comparison-search");
                var selected = view.Body.SelectedItem;
                Click(view.Swap);
                CheckBackup(view.Body.SelectedItem == selected && view.MatchCount.Text.Contains("1 / 4") &&
                    view.MatchCount.Text.Contains("左栏") && !view.CurrentHit.Left, "swap moved to a different occurrence");
                view.HandleKey(System.Windows.Input.Key.F3, ModifierKeys.Shift);
                CheckBackup(view.CurrentHit.Row.LeftNumber == 8 && view.MatchCount.Text.Contains("4 / 4"), "backward wrap");
                view.HandleKey(System.Windows.Input.Key.F3, ModifierKeys.None);
                CheckBackup(view.Body.SelectedItem == selected, "forward wrap");
                view.Query.Text = "静置";
                view.Filter.IsChecked = true;
                CheckBackup(view.CurrentHit == null && view.MatchCount.Text.Contains("未找到") &&
                    !view.FindNext.IsEnabled && !view.FindPrevious.IsEnabled, "unfiltered stale result");
                view.Filter.IsChecked = false;
                CheckBackup(view.MatchCount.Text.Contains("1 / 2"), "scope did not widen");
                view.Query.Text = "补充图";
                CheckBackup(view.MatchCount.Text.Contains("左栏") && view.CurrentHit.Row.Left == null, "one-sided search");
                view.Measure(new Size(640,440));
                view.Arrange(new Rect(0,0,640,440));
                view.UpdateLayout();
                CheckBackup(view.Body.ActualHeight > 210 && view.Query.ActualWidth > 135 &&
                    view.Swap.ActualWidth >= 62, "narrow search crowded out body or fields");
                CheckBackup(view.HandleKey(System.Windows.Input.Key.Escape, ModifierKeys.None) && view.Query.Text == "" &&
                    view.CurrentHit == null && !view.HandleKey(System.Windows.Input.Key.Escape, ModifierKeys.None), "Esc should clear search only once");
                CheckBackup(view.HandleKey(System.Windows.Input.Key.F7, ModifierKeys.None) && view.Body.SelectedItem == data.Changes.First(),
                    "F7 after closing search");
                return Task.CompletedTask;
            });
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

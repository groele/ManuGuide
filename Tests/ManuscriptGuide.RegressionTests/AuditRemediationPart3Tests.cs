using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunAuditRemediationPart3Tests()
        {
            Run("TaskPane manuscript ignore drawer lists entries and removes individual items without clearing others", () =>
            {
                string root = Path.Combine(Path.GetTempPath(), "mg-drawer-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(root);
                try
                {
                    string docPath = Path.Combine(root, "manuscript.docx");
                    string recovery = Path.Combine(root, "Recovery");
                    File.WriteAllBytes(docPath, new byte[] { 1, 2, 3, 4 });
                    ManuscriptIgnoreStore.Add(docPath, new IssueItem { RuleId = "data.value_unit_spacing", OriginalText = "3M" }, recovery);
                    ManuscriptIgnoreStore.Add(docPath, new IssueItem { RuleId = "cap.acronym_definition", OriginalText = "MOF" }, recovery);

                    Exception wpfError = null;
                    var sta = new System.Threading.Thread(() =>
                    {
                        try
                        {
                            var pane = new Manuscript_guide.UI.TaskPaneWPFControl();
                            try
                            {
                                pane.DisplayManuscriptIgnoresForTest(docPath, recovery);
                                var drawer = (System.Windows.Controls.Border)pane.FindName("panelManuscriptIgnoredDrawer");
                                var rows = (System.Windows.Controls.StackPanel)pane.FindName("manuscriptIgnoredRows");
                                var toggleBtn = (System.Windows.Controls.Button)pane.FindName("btnClearManuscriptIgnored");
                                AssertTrue(drawer.Visibility == System.Windows.Visibility.Visible && rows.Children.Count == 2,
                                    "expected drawer visible with 2 entries");
                                AssertTrue(((string)toggleBtn.Content).Contains("(2)"), "expected toggle count (2)");

                                // Click remove on the first row only.
                                var firstRow = (System.Windows.Controls.DockPanel)rows.Children[0];
                                var removeBtn = firstRow.Children.OfType<System.Windows.Controls.Button>().Single();
                                removeBtn.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));

                                AssertEqual(1, rows.Children.Count, "expected 1 remaining row after single remove");
                                AssertEqual(1, ManuscriptIgnoreStore.Load(docPath, recovery).Count, "expected 1 remaining persisted entry");
                            }
                            finally { pane.Shutdown(); }
                        }
                        catch (Exception ex) { wpfError = ex; }
                    });
                    sta.SetApartmentState(System.Threading.ApartmentState.STA);
                    sta.Start();
                    sta.Join();
                    if (wpfError != null) throw new InvalidOperationException("WPF ignore drawer test failed: " + wpfError.Message, wpfError);
                }
                finally
                {
                    if (Directory.Exists(root)) Directory.Delete(root, true);
                }
            });
        }
    }
}

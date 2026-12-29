using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunDocumentEvidenceTests()
        {
            RunBackupTest("Package evidence keeps selection indices without leaking paths, hidden text or markup", root =>
            {
                var main = PackageDoc(root, "<w:p><w:r><w:t>See Fig. 1.</w:t></w:r></w:p>" +
                    "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>SECRET_TABLE</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
                var figures = PackageText(root, PackageRole.Captions, "Figure 1. SECRET_FIGURE.");
                var result = PackageAudit.Run(new[] { main, new PackageInput(PackageRole.Response, main.Path), figures }, CancellationToken.None);
                var first = result.Evidence.First();
                var last = result.Evidence.Last();
                AssertTrue(!result.Complete && result.ReadCount == 2 && result.Evidence.Count == 2 &&
                    first.Evidence.Tables == 1 && first.Evidence.TableParagraphs == 1 &&
                    first.Position == 1 && last.Position == 3 && last.Role == PackageRole.Captions &&
                    last.Evidence.Source == "TXT" && !last.Evidence.Tables.HasValue, "wrong source mapping");
                foreach (string data in new[] { result.ToText(), result.ToHtml(), result.EvidenceSummary })
                    AssertTrue(!data.Contains("SECRET") && !data.Contains(root) && !data.Contains("file:"), "source leak");
                AssertTrue(result.EvidenceSummary.Contains("TXT") && result.EvidenceSummary.Contains("未完整读取 1") &&
                    result.ToHtml().Contains("表内段落 1"), "missing file evidence");
                return Task.CompletedTask;
            });
            RunBackupTest("Partial alternate content cannot be used for inferred missing figures or terms", root =>
            {
                var main = PackageDoc(root, "<w:p><w:r><w:t>See Fig. 4.</w:t></w:r>" +
                    "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'>" +
                    "<mc:Choice Requires='x'><w:r><w:t>SECRET</w:t></w:r></mc:Choice>" +
                    "<mc:Fallback><w:r><w:t>Alternative</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>");
                var figures = PackageText(root, PackageRole.Captions, "Figure 2. SECRET.");
                var result = PackageAudit.Run(new[] { main, figures }, CancellationToken.None);
                AssertTrue(!result.Complete && result.Evidence[0].Evidence.Partial &&
                    result.ReadCount == 1 && result.ReviewCount == 0 && result.UnknownCount > 0 &&
                    !result.ToHtml().Contains("SECRET") && result.ToText().Contains("已跳过"), "partial set treated as complete");
                return Task.CompletedTask;
            });
            RunBackupTest("Final-view revisions remain a review item even when figures and captions agree", root =>
            {
                var main = PackageDoc(root, "<w:p><w:ins w:id='2'><w:r><w:t>See Fig. 1.</w:t></w:r></w:ins>" +
                    "<w:del w:id='3'><w:r><w:delText>SECRET Fig. 7</w:delText></w:r></w:del></w:p>");
                var figures = PackageText(root, PackageRole.Captions, "Figure 1. Visible.");
                var result = PackageAudit.Run(new[] { main, figures }, CancellationToken.None);
                AssertTrue(result.Evidence.First().Evidence.Revisions == 2 && result.ReviewCount == 1 &&
                    result.Findings.Single(r => r.Level == "Review").Title.Contains("未决修订") &&
                    !result.ToText().Contains("SECRET") && result.ToHtml().Contains("修订标记 2"), "silent revision");
                return Task.CompletedTask;
            });
            Run("Printed and on-screen checklists share stable numbers and escape private hints", () =>
            {
                var result = new PackageResult(1, 1, new List<PackageFinding> {
                    new PackageFinding("Info", "i1", "summary"),
                    new PackageFinding("Review", "r1", "visible", "SECRET"),
                    new PackageFinding("Unknown", "u1", "<script>"),
                    new PackageFinding("Review", "r2", "visible") });
                string html = result.ToHtml();
                AssertTrue(result.OrderedFindings.Select(r => r.Title).SequenceEqual(new[] { "u1", "r1", "r2", "i1" }) &&
                    html.Contains("1 · 未核验</span>u1") && html.Contains("3 · 待确认</span>r2") &&
                    html.Contains("4 · 说明</span>i1") && html.Contains("&lt;script&gt;") &&
                    !html.Contains("SECRET") && !html.Contains("<script"), "redaction or row number drift");
            });
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunHeaderFooterPrivacyTests()
        {
            const string normal = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
            const string rel = "http://schemas.openxmlformats.org/package/2006/relationships";
            string Header(string inner) => "<w:hdr xmlns:w='" + normal + "'>" + inner + "</w:hdr>";
            string Footer(string inner) => "<w:ftr xmlns:w='" + strict + "'>" + inner + "</w:ftr>";
            string Text(string data) => "<w:r><w:t>" + data + "</w:t></w:r>";
            string Para(string data) => "<w:p>" + data + "</w:p>";
            List<PackageFinding> Inspect(params string[] pairs)
            {
                using (var buffer = new MemoryStream())
                {
                    using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, true))
                        for (int i = 0; i < pairs.Length; i += 2)
                            using (var writer = new StreamWriter(zip.CreateEntry(pairs[i]).Open(), new UTF8Encoding(false)))
                                writer.Write(pairs[i + 1]);
                    var before = buffer.ToArray();
                    buffer.Position = 0;
                    using (var zip = new ZipArchive(buffer, ZipArchiveMode.Read, true))
                    {
                        var rows = HeaderFooterPrivacy.Inspect(zip, CancellationToken.None);
                        var report = new PackageResult(1, 1, rows);
                        var output = report.ToText() + report.ToHtml() + report.ToPendingHtml();
                        AssertTrue(before.SequenceEqual(buffer.ToArray()) && rows.All(x => x.LocalHint == null) &&
                            !new[] { "SECRET", "example.org", "0000-0002", "header1.xml", "PRIVATE" }.Any(output.Contains),
                            "header privacy leaked identifiers or altered input");
                        return rows;
                    }
                }
            }

            Run("Blind header and strict footer join split runs but do not stop at a reference heading", () =>
            {
                var rows = Inspect("word/header1.xml", Header(Para(Text("References")) +
                    Para(Text("SECRET") + Text("@example.org")) + Para(Text("作者：") + Text("PRIVATE"))),
                    "word/footer3.xml", Footer(Para(Text("ORCID: 0000-0002-") + Text("1825-0097"))));
                AssertTrue(rows.Count == 2 && rows.All(x => x.Level == "Review") &&
                    rows.Any(x => x.Title.Contains("页眉") && x.Detail.Contains("邮箱") && x.Detail.Contains("署名")) &&
                    rows.Any(x => x.Title.Contains("页脚") && x.Detail.Contains("ORCID")), "detached run lost");
            });

            Run("Header privacy keeps paragraphs separate, ignores PAGE fields and accepts absent optional parts", () =>
            {
                var body = Para(Text("PRIVATE")) + Para(Text("@example.org")) +
                    Para(Text("SECRET") + "<w:r><w:br/></w:r>" + Text("@example.org")) +
                    Para(Text("Authors: [redacted]")) +
                    Para("<w:fldSimple w:instr=' PAGE '>" + Text("3") + "</w:fldSimple>");
                AssertTrue(Inspect().All(x => x.Level == "Info") &&
                    Inspect("word/header1.xml", Header(body), "word/footer1.xml", Footer(Para(Text("1 / 6"))))
                        .All(x => x.Level == "Info"), "ordinary page number or synthetic address flagged");
            });

            Run("Header relationships and author fields are reviewed without exposing link targets or assuming identity", () =>
            {
                const string links = "<Relationships xmlns='" + rel + "'>" +
                    "<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink' " +
                    "TargetMode='External' Target='mailto:SECRET@example.org'/></Relationships>";
                var body = Para("<w:hyperlink xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' " +
                    "r:id='rId1'><w:r><w:t>link</w:t></w:r></w:hyperlink>");
                var lost = Inspect("word/header1.xml", Header(body), "word/_rels/header2.xml.rels", links);
                AssertTrue(lost.Any(x => x.Level == "Unknown"), "link from another header concealed missing relationship");
                var field = Para("<w:r><w:instrText> LAST</w:instrText></w:r>" +
                    "<w:r><w:instrText>SAVEDBY \\* MERGEFORMAT </w:instrText></w:r>");
                var rows = Inspect("word/header1.xml", Header(body), "word/_rels/header1.xml.rels", links,
                    "word/footer2.xml", Footer(field + Para("<w:fldSimple w:instr=' AUTHOR '/>")));
                AssertTrue(rows.Count == 2 && rows.All(x => x.Level == "Review") &&
                    rows.Any(x => x.Title.Contains("页眉") && x.Detail.Contains("邮件链接")) &&
                    rows.Any(x => x.Title.Contains("页脚") && x.Detail.Contains("域指令不代表")), "link or field omitted");
            });

            Run("Unreadable header XML, duplicate entries, depth and expansion limits cannot clear a separate finding", () =>
            {
                var valid = Footer(Para(Text("SECRET@example.org")));
                var deep = Header(string.Concat(Enumerable.Repeat("<w:p>", 100)) +
                    string.Concat(Enumerable.Repeat("</w:p>", 100)));
                foreach (var xml in new[] { "<broken", "<hdr/>", deep, Header(new string(' ', 1024 * 1024)),
                    "<!DOCTYPE hdr [<!ENTITY disallowed 'SECRET'>]>" + Header(Para(Text("&disallowed;"))) })
                {
                    var rows = Inspect("word/header1.xml", xml, "word/footer1.xml", valid);
                    AssertTrue(rows.Any(r => r.Level == "Unknown" && r.Title.Contains("页眉")) &&
                        rows.Any(r => r.Level == "Review" && r.Title.Contains("页脚")), "partial claim or lost evidence");
                }
                AssertTrue(Inspect("word/header1.xml", Header(""), "word/HEADER1.xml", Header(""))
                    .Any(r => r.Level == "Unknown"), "ambiguous header accepted");
                var large = Header(new string(' ', 900000));
                AssertTrue(Inspect(Enumerable.Range(1, 5).SelectMany(i => new[] { "word/header" + i + ".xml", large }).ToArray())
                    .Any(r => r.Level == "Unknown"), "aggregate budget not enforced");
                using (var memory = new MemoryStream())
                using (var zip = new ZipArchive(memory, ZipArchiveMode.Create))
                {
                    try { HeaderFooterPrivacy.Inspect(zip, new CancellationToken(true)); }
                    catch (OperationCanceledException) { return; }
                    throw new InvalidOperationException("cancelled header inspection continued");
                }
            });
        }
    }
}

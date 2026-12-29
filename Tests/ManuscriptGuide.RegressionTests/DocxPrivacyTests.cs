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
        private static void RunDocxPrivacyTests()
        {
            const string core = "<a:coreProperties xmlns:a='http://schemas.openxmlformats.org/package/2006/metadata/core-properties'" +
                " xmlns:b='http://purl.org/dc/elements/1.1/'>";
            const string end = "</a:coreProperties>";
            const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
            const string props = "docProps/core.xml";
            const string marked = "<b:creator>SECRET_email@example.org</b:creator>";
            List<PackageFinding> Check(params string[] parts)
            {
                using (var buffer = new MemoryStream())
                {
                    using (var output = new ZipArchive(buffer, ZipArchiveMode.Create, true))
                        for (int i = 0; i < parts.Length; i += 2)
                            using (var writer = new StreamWriter(output.CreateEntry(parts[i]).Open(), new UTF8Encoding(false)))
                                writer.Write(parts[i + 1]);
                    var bytes = buffer.ToArray();
                    buffer.Position = 0;
                    using (var input = new ZipArchive(buffer, ZipArchiveMode.Read, true))
                    {
                        var rows = DocxPrivacy.Inspect(input, CancellationToken.None);
                        var report = new PackageResult(1, 1, rows);
                        AssertTrue(bytes.SequenceEqual(buffer.ToArray()) && rows.All(r => r.LocalHint == null) &&
                            !new[] { report.ToText(), report.ToHtml(), report.ToPendingHtml() }.Any(text => text.Contains("SECRET")),
                            "document mutated or private data escaped");
                        return rows;
                    }
                }
            }

            Run("Saved personal properties respect namespaces, blank values and private redaction", () =>
            {
                AssertTrue(Check().All(r => r.Level == "Info") &&
                    Check(props, core + "<b:creator> \t </b:creator><a:lastModifiedBy><![CDATA[ ]]></a:lastModifiedBy>" +
                        "<b:title>SECRET</b:title>" + end).All(r => r.Level == "Info"), "optional or blank property");
                var row = Check("DOCPROPS/Core.XML", core + marked +
                    "<a:lastModifiedBy><![CDATA[SECRET]]></a:lastModifiedBy>" + end).Single();
                AssertTrue(row.Level == "Review" && row.Detail.Contains("作者及最后保存者") &&
                    Check(props, core + "<a:lastModifiedBy>SECRET</a:lastModifiedBy>" + end).Single().Detail.StartsWith("最后保存者"),
                    "unrecognized personal properties");
            });

            Run("Anonymous comments, author initials and orphaned people records survive in both Word dialects", () =>
            {
                foreach (string ns in new[] { word, strict })
                {
                    string comments = "<c:comments xmlns:c='" + ns + "'><c:comment c:id='1'><c:p><c:r><c:t>SECRET</c:t>" +
                        "</c:r></c:p></c:comment><c:comment c:id='2' c:initials='SECRET'/></c:comments>";
                    var row = Check("word/comments.xml", comments).Single();
                    AssertTrue(row.Level == "Review" && row.Detail.Contains("2 条批注") &&
                        row.Detail.Contains("1 条含作者"), "anonymous or signed comment count");
                    AssertTrue(Check("word/comments.xml", "<c:comments xmlns:c='" + ns + "'/>").Single().Level == "Info",
                        "empty comments are optional");
                }
                const string people = "<p:people xmlns:p='http://schemas.microsoft.com/office/word/2012/wordml'>" +
                    "<p:person p:author='SECRET'><p:presenceInfo p:userId='SECRET'/></p:person></p:people>";
                AssertTrue(Check("word/people.xml", people).Single().Level == "Review", "orphaned author record");
            });

            Run("Duplicate, damaged, oversized and externally declared identity parts retain incomplete coverage", () =>
            {
                foreach (string bad in new[] { "", core + marked, core + "SECRET" + end, core + marked + marked + end,
                    core + "<a:creator>SECRET</a:creator>" + end, core + new string('z', 65536) + end,
                    "<!DOCTYPE test [<!ENTITY foreign SYSTEM 'file:///SECRET'>]>" + core + "<b:creator>&foreign;</b:creator>" + end })
                    AssertTrue(Check(props, bad).Single().Level == "Unknown", "incomplete core accepted");
                AssertTrue(Check(props, core + end, "docprops/CORE.XML", core + marked + end).Single().Level == "Unknown" &&
                    Check("word/comments2.xml", "<broken/>").Single().Level == "Unknown", "ambiguous location accepted");
                var mixed = Check(props, core + marked + end, "word/comments.xml", "<comments xmlns='urn:SECRET'/>");
                AssertTrue(mixed.Count(x => x.Level == "Unknown") == 1 && mixed.Count(x => x.Level == "Review") == 1,
                    "other unreadable part hid valid evidence");
                const string manifest = "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
                    "<Override PartName='/SECRET/custom.xml' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'/></Types>";
                AssertTrue(Check("[Content_Types].xml", manifest).Single().Level == "Unknown" &&
                    Check("[Content_Types].xml", manifest.Replace("/SECRET/custom.xml", "/word/comments.xml")).Single().Level == "Unknown" &&
                    Check("[Content_Types].xml", "<broken>").Single().Level == "Unknown", "custom or invalid part marked clear");
            });

            Run("Saved DOCX personal-data inspection honors cancellation before accessing the package", () =>
            {
                using (var buffer = new MemoryStream())
                using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create))
                {
                    try { DocxPrivacy.Inspect(zip, new CancellationToken(true)); }
                    catch (OperationCanceledException) { return; }
                    throw new InvalidOperationException("cancellation ignored");
                }
            });
        }
    }
}

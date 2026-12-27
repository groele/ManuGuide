using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        // Keep the XML fragments and binary payload synthetic. The external link must never be dereferenced.
        private static byte[] VersionPackage(string fault = "", bool strict = false)
        {
            string office = strict ? "http://purl.oclc.org/ooxml/officeDocument/relationships" :
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            string w = strict ? "http://purl.oclc.org/ooxml/wordprocessingml/main" :
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string rel = "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>";
            string main = fault == "macro" ? "application/vnd.ms-word.document.macroEnabled.main+xml" :
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
            using (var memory = new MemoryStream())
            {
                using (var zip = new ZipArchive(memory, ZipArchiveMode.Create, true))
                {
                    void Add(string name, string content)
                    {
                        using (var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)))
                            writer.Write(content);
                    }
                    if (fault != "no manifest")
                        Add("[Content_Types].xml", (fault == "dtd" ? "<!DOCTYPE Types>" : "") +
                            "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
                            "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>" +
                            "<Default Extension='xml' ContentType='application/xml'/>" +
                            "<Default Extension='png' ContentType='image/png'/>" +
                            "<Override PartName='/word/discarded.xml' ContentType='application/xml'/>" +
                            "<Override PartName='/word/document.xml' ContentType='" + main + "'/></Types>");
                    if (fault != "no root")
                        Add("_rels/.rels", rel + "<Relationship Id='rId1' Type='" + office + "/officeDocument' Target='" +
                            (fault == "wrong target" ? "/docProps/core.xml" : "/word/document.xml") + "' " +
                            (fault == "external main" ? "TargetMode='External'" : "") + "/></Relationships>");
                    Add("word/document.xml", "<w:document xmlns:w='" + w + "' xmlns:r='" + office +
                        "'><w:body><w:p><w:hyperlink r:id='link'><w:r><w:t>Example</w:t></w:r></w:hyperlink>" +
                        "<w:drawing r:embed='picture'/></w:p></w:body></w:document>");
                    Add("word/_rels/document.xml.rels", rel +
                        "<Relationship Id='link' Type='" + office + "/hyperlink' Target='https://example.invalid/' TargetMode='External'/>" +
                        "<Relationship Id='property' Type='" + office + "/customXml' Target='../docProps/core.xml'/>" +
                        "<Relationship Id='" + (fault == "unknown id" ? "other" : fault == "duplicate id" ? "link" : "picture") +
                        "' Type='" + office + "/image' Target='" + (fault == "escape" ? "../../" : "") +
                        "media/first%20figure.png'/></Relationships>");
                    if (fault != "no core") Add("docProps/core.xml", "<core/>");
                    if (fault == "vba") Add("word/vbaProject.bin", "test");
                    if (fault == "duplicate part") Add("word/media/FIRST%20FIGURE.png", "test");
                    if (fault != "no image") Add("word/media/first figure.png", fault == "empty image" ? "" : new string('A', 77777));
                }
                return memory.ToArray();
            }
        }

        private static void RunVersionPackageTests()
        {
            var token = CancellationToken.None;
            RunBackupTest("Version OPC accepts strict and standard DOCX, spare overrides and offline external links", root =>
            {
                foreach (bool strict in new[] { false, true })
                {
                    byte[] bytes = VersionPackage(strict: strict);
                    PackageReader.VersionText(bytes, token, true);
                    CheckBackup(PackageReader.VersionText(bytes, token).Contains("Example"), "missing text");
                }
                var extract = PackageDoc(root, "<w:p><w:r><w:t>Extract</w:t></w:r></w:p>").Path;
                CheckBackup(PackageReader.ReadText(extract, token).Contains("Extract"), "text-only reader changed");
                VersionDenied(() => PackageReader.VersionText(File.ReadAllBytes(extract), token, true));
                return Task.CompletedTask;
            });
            RunBackupTest("Version OPC rejects broken manifests, unknown internal links, duplicates and macro content", root =>
            {
                foreach (var fault in new[] { "no manifest", "no root", "macro", "dtd", "external main", "wrong target", "no core",
                    "vba", "no image", "empty image", "escape", "unknown id", "duplicate id", "duplicate part" })
                {
                    var bad = VersionPackage(fault);
                    VersionDenied(() => PackageReader.VersionText(bad, token, true));
                    VersionDenied(() => PackageReader.VersionText(bad, token));
                }
                return Task.CompletedTask;
            });
            RunBackupTest("Version OPC verifies payload CRC even when local and central metadata match", root =>
            {
                byte[] bytes = VersionPackage();
                int end = bytes.Length - 22;
                int pos = BitConverter.ToInt32(bytes, end + 16), last = pos;
                while (pos < end)
                {
                    last = pos;
                    pos += 46 + BitConverter.ToUInt16(bytes, pos + 28) + BitConverter.ToUInt16(bytes, pos + 30) +
                        BitConverter.ToUInt16(bytes, pos + 32);
                }
                int local = BitConverter.ToInt32(bytes, last + 42);
                var badCrc = (byte[])bytes.Clone();
                badCrc[local + 14] ^= 1;
                badCrc[last + 16] ^= 1;
                VersionDenied(() => PackageReader.VersionText(badCrc, token, true));
                int offset = local + 30 + BitConverter.ToUInt16(bytes, local + 26) + BitConverter.ToUInt16(bytes, local + 28);
                // A random bit in the compressed repeat can still decode to identical bytes.
                // Force the reserved DEFLATE block type and keep the CRC test independent.
                CheckBackup(BitConverter.ToUInt16(bytes, local + 8) == 8, "expected a deflated test entry");
                bytes[offset] |= 6;
                VersionDenied(() => PackageReader.VersionText(bytes, token, true));
                return Task.CompletedTask;
            });
        }
    }
}

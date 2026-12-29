using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunPackageReaderEvidenceTests()
        {
            var token = CancellationToken.None;
            const string visible = "<w:r><w:t>Visible</w:t></w:r>";
            const string alternate = "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'>";
            void Denied(Action inspect, string reason)
            {
                try { inspect(); }
                catch (InvalidDataException error)
                {
                    CheckBackup(error.Message.Contains(reason) && !error.Message.Contains("SECRET"), "wrong read limitation");
                    return;
                }
                throw new InvalidOperationException("Unsafe text projection");
            }

            RunBackupTest("File stamps detect restored timestamps and equal-size edits across SHA-256 read blocks", root =>
            {
                var input = PackageText(root, PackageRole.Main, new string('x', 140000));
                var before = PackageReader.Read(input.Path, token);
                var original = File.ReadAllBytes(input.Path);
                DateTime time = File.GetLastWriteTimeUtc(input.Path);
                CheckBackup(before.Stamp.SameVersion(PackageReader.Read(input.Path, token).Stamp) &&
                    !before.Stamp.SameVersion(null) && before.StillCurrent(token), "unstable stamp");
                foreach (int offset in new[] { 3, 65535, 65536, original.Length - 1 })
                {
                    var copy = (byte[])original.Clone();
                    copy[offset] = (byte)'z';
                    File.WriteAllBytes(input.Path, copy);
                    File.SetLastWriteTimeUtc(input.Path, time);
                    var edited = PackageReader.Read(input.Path, token);
                    CheckBackup(before.MetadataCurrent(token) && !before.StillCurrent() &&
                        !before.Stamp.SameVersion(edited.Stamp) && edited.StillCurrent(token) &&
                        edited.Text[offset - 3] == 'z', "same-metadata edit crossed an unchecked block");
                }
                File.WriteAllBytes(input.Path, original);
                File.SetLastWriteTimeUtc(input.Path, time);
                CheckBackup(before.Stamp.StillCurrent(token) && original.SequenceEqual(File.ReadAllBytes(input.Path)),
                    "restoration or read-only check failed");
                File.SetLastWriteTimeUtc(input.Path, time.AddMinutes(-1));
                CheckBackup(!before.StillCurrent(token) &&
                    !before.Stamp.SameVersion(PackageReader.Read(input.Path, token).Stamp), "timestamp-only change missed");
                return Task.CompletedTask;
            });

            RunBackupTest("DOCX file stamps cover non-story bytes without treating partial text as complete", root =>
            {
                var doc = PackageDoc(root, "<w:p>" + visible + alternate +
                    "<mc:Fallback>" + visible + "</mc:Fallback></mc:AlternateContent></w:p>");
                // A valid one-byte ZIP comment changes no paragraph, XML part or CRC.
                var archive = File.ReadAllBytes(doc.Path);
                CheckBackup(BitConverter.ToUInt32(archive, archive.Length - 22) == 0x06054b50,
                    "fixture already has a ZIP comment");
                archive[archive.Length - 2] = 1;
                var a = archive.Concat(new[] { (byte)'A' }).ToArray();
                File.WriteAllBytes(doc.Path, a);
                DateTime time = File.GetLastWriteTimeUtc(doc.Path);
                var first = PackageReader.Read(doc.Path, token);
                a[a.Length - 1] = (byte)'B';
                File.WriteAllBytes(doc.Path, a);
                File.SetLastWriteTimeUtc(doc.Path, time);
                var second = PackageReader.Read(doc.Path, token);
                CheckBackup(first.Evidence.Partial && second.Evidence.Partial && first.Text == second.Text &&
                    first.MetadataCurrent(token) && !first.Stamp.StillCurrent(token) && second.StillCurrent() &&
                    !first.Stamp.SameVersion(second.Stamp), "non-story edit or scope omitted");
                Denied(() => PackageReader.ReadText(doc.Path, token), "可选正文");
                return Task.CompletedTask;
            });

            RunBackupTest("Detached stamps preserve path identity, release handles and propagate cancelled rechecks", root =>
            {
                var input = PackageText(root, PackageRole.Response, "SECRET response");
                var stamp = PackageReader.Read(input.Path, token).Stamp;
                using (File.Open(input.Path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                    CheckBackup(!stamp.StillCurrent(token), "locked file approved");
                CheckBackup(stamp.StillCurrent(token), "lock persisted");
                string other = Path.Combine(root, "another.txt");
                File.Copy(input.Path, other);
                File.SetLastWriteTimeUtc(other, File.GetLastWriteTimeUtc(input.Path));
                CheckBackup(!stamp.SameVersion(PackageReader.Read(other, token).Stamp), "copy misidentified as original");
                File.Move(input.Path, Path.Combine(root, "moved.txt"));
                CheckBackup(!stamp.StillCurrent(token) && !stamp.ToString().Contains("SECRET"), "missing or exposed file");
                try { stamp.StillCurrent(new CancellationToken(true)); throw new InvalidOperationException("cancel ignored"); }
                catch (OperationCanceledException) { }
                return Task.CompletedTask;
            });

            RunBackupTest("DOCX counts explicit main-story evidence, nested tables, empty paragraphs and language runs", root =>
            {
                var item = PackageDoc(root,
                    "<w:p><w:pPr><w:pStyle w:val='Caption'/></w:pPr>" +
                    "<w:r><w:rPr><w:lang w:val='en-US'/></w:rPr><w:t>One</w:t><w:t>!</w:t></w:r>" +
                    "<w:r><w:rPr><w:lang w:bidi='ar-SA'/></w:rPr><w:t> </w:t></w:r>" +
                    "<w:r><w:rPr><w:vanish/><w:specVanish/><w:lang w:val='fr-FR'/></w:rPr><w:t>SECRET</w:t></w:r>" +
                    "<w:r><w:rPr><w:vanish w:val='off'/><w:lang w:eastAsia='zh-CN'/></w:rPr><w:t>图</w:t></w:r>" +
                    "<w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>SECRET</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>" +
                    "<w:p/><w:tbl><w:tr><w:tc><w:p><w:pPr><w:pStyle w:val='题注'/></w:pPr>" + visible + "</w:p>" +
                    "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>" +
                    "<w:p><w:pPr><w:pStyle w:val='CaptionNote'/></w:pPr>" + visible + "</w:p>");
                var bytes = File.ReadAllBytes(item.Path);
                var result = PackageReader.Read(item.Path, token);
                var e = result.Evidence;
                CheckBackup(result.Text == "One! 图\r\rVisible\r\r\rVisible\r" && e.Source == "DOCX" && !e.Partial,
                    "visible paragraphs changed");
                CheckBackup(e.Paragraphs == 6 && e.Tables == 2 && e.TableParagraphs == 3 && e.CaptionStyles == 2 &&
                    e.LanguageRuns == 2 && e.HiddenRuns == 1 && e.Revisions == 0, "incorrect main-story counts");
                CheckBackup(bytes.SequenceEqual(File.ReadAllBytes(item.Path)) && result.StillCurrent(), "source changed");
                var controls = PackageDoc(root, "<w:p><w:pPr><w:tabs><w:tab w:val='left' w:pos='720'/></w:tabs></w:pPr>" +
                    "<w:r><w:t>p</w:t><w:noBreakHyphen/><w:t>type</w:t><w:tab/><w:t>A</w:t><w:softHyphen/><w:t>B</w:t></w:r></w:p>");
                CheckBackup(PackageReader.ReadText(controls.Path, token) == "p\u2011type\tA\u00adB\r", "layout or text controls changed");
                const string ruby = "<w:ruby><w:rt><w:r><w:t>SECRET</w:t></w:r></w:rt>" +
                    "<w:rubyBase><w:r><w:t>文</w:t></w:r></w:rubyBase></w:ruby>";
                var nested = PackageDoc(root, "<w:p><w:r>" + ruby + "<w:t>字</w:t></w:r>" +
                    "<w:r><w:rPr><w:vanish/></w:rPr>" + ruby + "</w:r></w:p>");
                CheckBackup(PackageReader.ReadText(nested.Path, token) == "文字\r", "phonetic or hidden annotation leaked");
                return Task.CompletedTask;
            });

            RunBackupTest("TXT has no document structure and strict DOCX still reports main-story counts", root =>
            {
                var text = PackageText(root, PackageRole.Main, "Figure 1. 结果\r\nTable 1.");
                var e = PackageReader.Read(text.Path, token).Evidence;
                CheckBackup(e.Source == "TXT" && !e.Partial && e.Paragraphs == null && e.Tables == null &&
                    e.TableParagraphs == null && e.CaptionStyles == null && e.LanguageRuns == null &&
                    e.HiddenRuns == null && e.Revisions == null, "plain text claimed Word structure");
                var path = Path.Combine(root, "strict.docx");
                File.WriteAllBytes(path, VersionPackage(strict: true));
                var strict = PackageReader.Read(path, token).Evidence;
                CheckBackup(strict.Paragraphs == 1 && strict.Tables == 0 && strict.LanguageRuns == 0 &&
                    strict.HiddenRuns == 0 && strict.Revisions == 0 && !strict.Partial, "strict namespace ignored");
                try { PackageReader.Read(path, new CancellationToken(true)); throw new InvalidOperationException("cancel ignored"); }
                catch (OperationCanceledException) { }
                return Task.CompletedTask;
            });

            RunBackupTest("DOCX final text omits old formatting, deletions and moved sources without mutating revisions", root =>
            {
                string story = "<w:p><w:pPr><w:pPrChange><w:pPr><w:pStyle w:val='Caption'/></w:pPr></w:pPrChange></w:pPr>" +
                    "<w:r><w:rPr><w:rPrChange><w:rPr><w:vanish/><w:lang w:val='fr'/></w:rPr></w:rPrChange></w:rPr><w:t>A</w:t></w:r>" +
                    "<w:del><w:r><w:delText>SECRET</w:delText></w:r></w:del>" +
                    "<w:ins><w:r><w:t>B</w:t></w:r></w:ins>" +
                    "<w:moveFrom><w:r><w:t>SECRET</w:t></w:r></w:moveFrom>" +
                    "<w:moveTo><w:r><w:t>C</w:t></w:r></w:moveTo></w:p>";
                var item = PackageDoc(root, story);
                var before = File.ReadAllBytes(item.Path);
                var result = PackageReader.Read(item.Path, token);
                var e = result.Evidence;
                CheckBackup(result.Text == "ABC\r" && e.Revisions == 6 && e.CaptionStyles == 0 &&
                    e.LanguageRuns == 0 && e.HiddenRuns == 0 && !e.Partial, "historical markup changed final text");
                Denied(() => PackageReader.ReadText(item.Path, token), "未决修订");
                CheckBackup(before.SequenceEqual(File.ReadAllBytes(item.Path)), "read accepted changes in the original");
                var path = Path.Combine(root, "history.docx");
                File.WriteAllBytes(path, VersionPackage());
                using (var file = File.Open(path, FileMode.Open, FileAccess.ReadWrite))
                using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
                {
                    zip.GetEntry("word/document.xml").Delete();
                    using (var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open(), new UTF8Encoding(false)))
                        writer.Write("<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>" +
                            "<w:body>" + story + "</w:body></w:document>");
                }
                CheckBackup(PackageReader.VersionText(File.ReadAllBytes(path), token) == result.Text, "version projection diverged");
                return Task.CompletedTask;
            });

            RunBackupTest("DOCX ambiguous revision boundaries and malformed inline revisions stay unavailable", root =>
            {
                foreach (string story in new[] {
                    "<w:p><w:del/></w:p>", "<w:p><w:moveFrom></w:moveFrom></w:p>",
                    "<w:p><w:r><w:ins>" + visible + "</w:ins></w:r></w:p>",
                    "<w:p><w:pPr><w:rPr><w:del/></w:rPr></w:pPr></w:p>",
                    "<w:tbl><w:tr><w:trPr><w:ins/></w:trPr></w:tr></w:tbl>",
                    "<w:tbl><w:tr><w:tc><w:tcPr><w:cellDel/></w:tcPr></w:tc></w:tr></w:tbl>" })
                {
                    var item = PackageDoc(root, "<w:p>" + visible + "</w:p>" + story);
                    Denied(() => PackageReader.Read(item.Path, token), "未决修订");
                }
                return Task.CompletedTask;
            });

            RunBackupTest("DOCX text alternatives mark coverage unknown while drawing-only branches remain outside the story", root =>
            {
                var item = PackageDoc(root, "<w:p>" + visible + alternate +
                    "<mc:Choice Requires='x'><w:r><w:t>SECRET-A</w:t></w:r></mc:Choice>" +
                    "<mc:Fallback><w:r><w:t>SECRET-B</w:t></w:r></mc:Fallback></mc:AlternateContent>" +
                    visible + "</w:p>");
                var result = PackageReader.Read(item.Path, token);
                CheckBackup(result.Text == "VisibleVisible\r" && result.Evidence.Partial &&
                    result.Evidence.Paragraphs == null && result.Evidence.HiddenRuns == null,
                    "alternative text was merged or reported as complete");
                Denied(() => PackageReader.ReadText(item.Path, token), "可选正文");
                var onlyChoice = PackageDoc(root, alternate + "<mc:Fallback><w:p>" + visible +
                    "</w:p></mc:Fallback></mc:AlternateContent>");
                var unknown = PackageReader.Read(onlyChoice.Path, token);
                CheckBackup(unknown.Text.Length == 0 && unknown.Evidence.Partial && unknown.Evidence.Paragraphs == null,
                    "all-alternative document lost its coverage warning");
                Denied(() => PackageReader.ReadText(onlyChoice.Path, token), "可选正文");
                var blank = PackageDoc(root, "<w:p/>");
                Denied(() => PackageReader.Read(blank.Path, token), "未读取到");
                var graphic = PackageDoc(root, "<w:p>" + visible + alternate +
                    "<mc:Choice Requires='x'><w:drawing><w:txbxContent><w:p>" + visible +
                    "</w:p></w:txbxContent></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback>" +
                    "</mc:AlternateContent></w:p>");
                var graphical = PackageReader.Read(graphic.Path, token);
                CheckBackup(!graphical.Evidence.Partial && graphical.Evidence.Paragraphs == 1 &&
                    graphical.Text == "Visible\r", "graphic alternatives polluted story");
                return Task.CompletedTask;
            });

            RunBackupTest("DOCX explicit language counts only visible results and hidden-only fields remain unresolved", root =>
            {
                const string tagged = "<w:r><w:rPr><w:lang w:val='de-DE'/></w:rPr>";
                string head = "<w:p>" + visible + "<w:r><w:fldChar w:fldCharType='begin'/></w:r>" +
                    tagged + "<w:instrText>SECRET</w:instrText></w:r>" +
                    "<w:r><w:fldChar w:fldCharType='separate'/></w:r>";
                const string tail = "<w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>";
                var item = PackageDoc(root, head + tagged + "<w:t>42</w:t></w:r>" + tail);
                var result = PackageReader.Read(item.Path, token);
                CheckBackup(result.Text == "Visible42\r" && result.Evidence.LanguageRuns == 1, "field evidence leaked");
                var hidden = PackageDoc(root, head + "<w:r><w:rPr><w:vanish/></w:rPr><w:t>42</w:t></w:r>" + tail);
                Denied(() => PackageReader.Read(hidden.Path, token), "域");
                return Task.CompletedTask;
            });
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionHostTests()
        {
            RunBlindSubmissionChecks();
            Run("Submission host returns unknowns when no Word document is available", () =>
            {
                var rows = SubmissionHost.Inspect(null, out var text);
                AssertTrue(text == null && rows.Count == 8 && rows.All(r => r.Level == SubmissionLevel.Unknown) &&
                    rows.Select(r => r.Title).Distinct().Count() == rows.Count, "missing host reported as clean");
            });

            Run("Submission bookmark checks require verified names and preserve uncertainty on partial lists", () =>
            {
                var rows = new List<SubmissionCheck>();
                var name = "mg_key_" + Guid.NewGuid().ToString("N");
                string[] names = Enumerable.Range(1, 40).Select(i => "mg_sub_author_" + i).ToArray();
                SubmissionHost.AddBookmarks(rows, 0, () => { throw new Exception("empty bulk"); },
                    _ => { throw new Exception("empty lookup"); });
                AssertEqual(SubmissionLevel.Info, rows.Single().Level, "empty bookmark collection");
                rows.Clear();
                SubmissionHost.AddBookmarks(rows, names.Length, () => names, _ => { throw new Exception("bulk fallback"); });
                AssertEqual(SubmissionLevel.Info, rows.Single().Level, "author lookalike reported");
                rows.Clear();
                names[0] = name;
                SubmissionHost.AddBookmarks(rows, names.Length, () => names, _ => { throw new Exception("bulk fallback"); });
                AssertTrue(rows.Single().Level == SubmissionLevel.Attention && !rows[0].Detail.Contains(name),
                    "bulk listing lost a plugin mark or exposed its identifier");
                rows.Clear();
                int calls = 0;
                SubmissionHost.AddBookmarks(rows, names.Length, () => Enumerable.Repeat(name, names.Length).ToArray(),
                    i => { ++calls; return names[i - 1]; }, () => false);
                AssertTrue(calls == SubmissionHost.ObjectLimit && rows.Any(r => r.Level == SubmissionLevel.Attention) &&
                    rows.Any(r => r.Level == SubmissionLevel.Unknown), "ambiguous listing or bounded fallback");
                rows.Clear();
                SubmissionHost.AddBookmarks(rows, 100000, () => { throw new Exception("unbounded bulk"); },
                    _ => { throw new COMException(); }, () => false);
                AssertEqual(SubmissionLevel.Unknown, rows.Single().Level, "failed inspection reported clean");
            });

            Run("Submission small bookmark sets use one validated lookup and fall back on incomplete Word listings", () =>
            {
                var rows = new List<SubmissionCheck>();
                var plugin = "mg_key_" + Guid.NewGuid().ToString("N");
                var names = Array.CreateInstance(typeof(string), new[] { 2 }, new[] { 1 });
                names.SetValue("ordinary", 1);
                names.SetValue(plugin, 2);
                int calls = 0;
                SubmissionHost.AddBookmarks(rows, 2, () => { ++calls; return names; },
                    i => { throw new Exception("unnecessary bookmark read"); });
                AssertTrue(calls == 1 && rows.Single().Level == SubmissionLevel.Attention, "one-based bulk lookup");
                rows.Clear();
                int individual = 0;
                SubmissionHost.AddBookmarks(rows, 2, () => new[] { "ordinary" },
                    i => { ++individual; return (string)names.GetValue(i); }, () => false);
                AssertTrue(individual == 2 && rows.Single().Level == SubmissionLevel.Attention, "incomplete list hid a bookmark");
                rows.Clear();
                SubmissionHost.AddBookmarks(rows, 1, () => { throw new Exception("single bookmark bulk call"); },
                    i => i == 1 ? "ordinary" : null, () => false);
                AssertTrue(rows.Single().Level == SubmissionLevel.Info, "single bookmark fast path");
            });

            Run("Submission object types distinguish links, embedded media and containers", () =>
            {
                var linked = SubmissionHost.ObjectKind.Linked;
                var other = SubmissionHost.ObjectKind.Other;
                var container = SubmissionHost.ObjectKind.Container;
                AssertTrue(SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLinkedPicture) == linked &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLinkedPictureHorizontalLine) == linked &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLinkedOLEObject) == linked &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoLinkedPicture) == linked &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoLinkedOLEObject) == linked &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapePicture) == other &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoEmbeddedOLEObject) == other &&
                    SubmissionHost.Classify(Office.MsoShapeType.msoGroup) == container &&
                    SubmissionHost.Classify(Word.WdInlineShapeType.wdInlineShapeLockedCanvas) == container,
                    "incorrect direct-link or container classification");
            });

            Run("Submission object limits and failed reads never conceal a known dependency", () =>
            {
                var rows = new List<SubmissionCheck>();
                int calls = 0;
                SubmissionHost.AddObjects(rows, "test", 100000, i =>
                {
                    AssertEqual(++calls, i, "Word collections have one-based indices");
                    return SubmissionHost.ObjectKind.Other;
                }, () => false);
                AssertTrue(calls == SubmissionHost.ObjectLimit && rows.Single().Level == SubmissionLevel.Unknown,
                    "large collection scanned in full or reported complete");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 3, i => { throw new Exception("past deadline"); }, () => true);
                AssertTrue(rows.Single().Level == SubmissionLevel.Unknown, "missed object read deadline");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 3, i =>
                {
                    if (i == 2) throw new COMException("PRIVATE_SOURCE_NAME");
                    return SubmissionHost.ObjectKind.Linked;
                }, () => false);
                AssertTrue(rows.Count == 2 && rows.Any(r => r.Level == SubmissionLevel.Attention) &&
                    rows.Any(r => r.Level == SubmissionLevel.Unknown) &&
                    rows.All(r => !r.Detail.Contains("PRIVATE_SOURCE_NAME")), "lost dependency or exposed a source");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 1, i => SubmissionHost.ObjectKind.Container, () => false);
                AssertTrue(rows.Single().Level == SubmissionLevel.Unknown, "group members assumed checked");
                rows.Clear();
                SubmissionHost.AddObjects(rows, "test", 1, i => SubmissionHost.ObjectKind.Other, () => false);
                AssertTrue(rows.Single().Level == SubmissionLevel.Info, "ordinary embedded object reported linked");
            });
        }

        private static void RunBlindSubmissionChecks()
        {
            const string head = "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " +
                "xmlns:dc=\"http://purl.org/dc/elements/1.1/\">";
            const string tail = "</cp:coreProperties>";
            SubmissionCheck Property(string xml)
            {
                using (var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml)))
                    return SubmissionHost.InspectCoreProperties(stream);
            }
            void Redacted(IEnumerable<SubmissionCheck> rows)
            {
                foreach (var row in rows)
                {
                    string output = row.Title + " " + row.Detail;
                    AssertTrue(row.Target == null && !output.Contains("PRIVATE") && !output.Contains("0000-0002") &&
                        !output.Contains("example.org") && !output.Contains("Faraway") && !output.Contains("某某大学"),
                        "identity, source text or location escaped into a report");
                }
            }

            Run("Blind review stays opt-in and rejects unsupported metadata sources", () =>
            {
                var normal = SubmissionHost.Inspect(null, out string text);
                var blind = SubmissionHost.Inspect(null, out text, true);
                AssertTrue(normal.All(x => x.Title != SubmissionHost.IdentityTitle && x.Title != SubmissionHost.PrivacyTitle) &&
                    blind.Count == normal.Count + 2 && blind.All(x => x.Level == SubmissionLevel.Unknown) && text == null,
                    "missing host produced a clean result or enabled blind checks by default");
                AssertTrue(SubmissionHost.IsLocalPackageName(@"C:\paper.docx") &&
                    SubmissionHost.IsLocalPackageName(@"D:\paper.DOCM") &&
                    !SubmissionHost.IsLocalPackageName(@"\\server\share\paper.docx") &&
                    !SubmissionHost.IsLocalPackageName("https://example.org/paper.docx") &&
                    !SubmissionHost.IsLocalPackageName(@"C:\paper.doc") &&
                    !SubmissionHost.IsLocalPackageName(@"C:\file:other.docx"), "source gate");
            });

            Run("Blind core properties check presence only and reject malformed metadata", () =>
            {
                var clean = Property(head + "<dc:title>PRIVATE_TITLE</dc:title><dc:creator>  </dc:creator>" +
                    "<cp:lastModifiedBy/>" + tail);
                var author = Property(head + "<dc:creator>PRIVATE_AUTHOR</dc:creator>" + tail);
                var editor = Property(head + "<cp:lastModifiedBy>PRIVATE_EDITOR</cp:lastModifiedBy>" + tail);
                var both = Property(head + "<dc:creator>PRIVATE_AUTHOR</dc:creator>" +
                    "<cp:lastModifiedBy>PRIVATE_EDITOR</cp:lastModifiedBy>" + tail);
                var invalid = Property(head + "<dc:creator>PRIVATE_UNCLOSED");
                var dtd = Property("<!DOCTYPE a [<!ENTITY test 'PRIVATE_ENTITY'>]>" + head + tail);
                var oversized = Property(head + "<dc:title>" + new string('z', 70000) + "</dc:title>" + tail);
                AssertTrue(clean.Level == SubmissionLevel.Info && author.Level == SubmissionLevel.Attention &&
                    editor.Level == SubmissionLevel.Attention && both.Level == SubmissionLevel.Attention &&
                    author.Detail != editor.Detail && invalid.Level == SubmissionLevel.Unknown &&
                    dtd.Level == SubmissionLevel.Unknown && oversized.Level == SubmissionLevel.Unknown,
                    "core metadata status, XML safety or independent field detection");
                Redacted(new[] { clean, author, editor, both, invalid, dtd, oversized });
            });

            Run("Blind text flags visible contact and affiliation evidence without retaining excerpts", () =>
            {
                var rows = SubmissionHost.InspectBlindText("PRIVATE_TITLE\r1 Department of Materials, Faraway University\r" +
                    "ORCID iD: 0000-0002-1825-0097\rAbstract\rPRIVATE_CONTACT+alias@example.org\rIntroduction");
                AssertTrue(rows.Count(r => r.Title == SubmissionHost.EmailTitle && r.Level == SubmissionLevel.Attention) == 1 &&
                    rows.Any(r => r.Title == SubmissionHost.OrcidTitle && r.Level == SubmissionLevel.Attention) &&
                    rows.Any(r => r.Title == SubmissionHost.AffiliationTitle && r.Level == SubmissionLevel.Review),
                    "missed visible contact or front matter institution");
                Redacted(rows);
                rows = SubmissionHost.InspectBlindText("作者单位：某某大学物理学院\nhttps://orcid.org/0000-0002-1825-0097");
                AssertTrue(rows.Any(r => r.Title == SubmissionHost.AffiliationTitle) &&
                    rows.Any(r => r.Title == SubmissionHost.OrcidTitle), "Chinese affiliation or ORCID URL missed");
                Redacted(rows);
            });

            Run("Blind screening finds mixed disclosures beyond the title page without exposing their text", () =>
            {
                string body = "Abstract\r" + string.Concat(Enumerable.Repeat("This paragraph contains no contact details.\r", 100));
                foreach (string label in new[] { "Authors: [redacted], PRIVATE_COAUTHOR", "作者：【匿名】、PRIVATE_AUTHOR",
                    "Corresponding author: " + new string('p', 450), "Affiliations: PRIVATE_INSTITUTE",
                    "工作单位：PRIVATE_INSTITUTE", "通信作者：PRIVATE_CONTACT" })
                {
                    var rows = SubmissionHost.InspectBlindText(body + label + "\r作者ORCID：0000-0002-1825-0097\rPRIVATE@example.org");
                    AssertTrue(rows.Count(r => r.Title == SubmissionHost.AffiliationTitle) == 1 &&
                        rows.Count(r => r.Title == SubmissionHost.OrcidTitle) == 1 &&
                        rows.Count(r => r.Title == SubmissionHost.EmailTitle) == 1, "missed late, partial or long disclosure");
                    Redacted(rows);
                }
                foreach (string heading in new[] { "7. References (参考文献)", "参考文献（References）", "III. Reference  List" })
                {
                    var rows = SubmissionHost.InspectBlindText(body + "作者：【匿名】。\r" + heading + "\rPRIVATE@example.org");
                    AssertTrue(rows.All(r => r.Level == SubmissionLevel.Info), "bibliography or anonymous label reported");
                    Redacted(rows);
                }
                var incomplete = SubmissionHost.InspectBlindText("Abstract\r" + string.Concat(Enumerable.Repeat("Body.\r", 50001)));
                AssertTrue(incomplete.Any(r => r.Level == SubmissionLevel.Unknown), "fast path skipped the scope limit");
            });

            Run("Blind text excludes cited identities, withheld labels and weak patterns", () =>
            {
                foreach (string heading in new[] { "References", "6. References", "参考文献：", "Works Cited", "Bibliography" })
                {
                    var rows = SubmissionHost.InspectBlindText("Authors: [redacted]\rAuthor contributions: no names.\r" +
                        "Abstract\rUse of ORCID does not identify this study. a@b\r" + heading +
                        "\rAuthor: PRIVATE_CITED\rPRIVATE_CITED@example.org\rORCID: 0000-0002-1825-0097");
                    AssertTrue(rows.All(x => x.Level == SubmissionLevel.Info), "weak or bibliographic evidence flagged");
                    Redacted(rows);
                }
                foreach (var input in new[] { null, "   ", new string('x', 17000), "\u0013PRIVATE_CODE@example.org\u0015" })
                {
                    var rows = SubmissionHost.InspectBlindText(input);
                    AssertTrue(rows.Any(x => x.Level == SubmissionLevel.Unknown) &&
                        rows.All(x => x.Level != SubmissionLevel.Attention), "incomplete or hidden evidence treated as visible");
                    Redacted(rows);
                }
            });
        }

        private static void RunSubmissionHostWordTests()
        {
            RunBackupTest("Word and saved DOCX report a real main-story table and invalidate stale structure", root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    word.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    doc = word.Documents.Add();
                    doc.TrackRevisions = false;
                    doc.Content.Text = "Results\rSee Fig. 1.\rFigure 1. Visible.\r";
                    int position = doc.Content.End - 1;
                    var table = doc.Tables.Add(doc.Range(position, position), 2, 2);
                    table.Cell(1, 1).Range.Text = "SECRET_TABLE";
                    string path = Path.Combine(root, "structure.docx");
                    doc.SaveAs2(path, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                    var state = new SubmissionHost.ExportState();
                    string original = doc.Content.Text;
                    SubmissionHost.Capture(doc, out var visible, false, out _, true, state);
                    var saved = PackageReader.Read(path, CancellationToken.None);
                    var report = PackageAudit.Run(new[] { new PackageInput(PackageRole.Main, path) }, CancellationToken.None);
                    CheckBackup(state.Tables == 1 && state.Tables == saved.Evidence.Tables &&
                        saved.Evidence.TableParagraphs == 4 && state.Paragraphs == doc.Paragraphs.Count &&
                        visible.Contains("SECRET_TABLE") && saved.Text.Contains("SECRET_TABLE") &&
                        !report.ToHtml().Contains("SECRET_TABLE") && report.ReviewCount == 0 &&
                        state.IsCurrent(doc) && doc.Saved && doc.Content.Text == original, "table evidence or original changed");
                    table.Rows.Add();
                    state.Saved = doc.Saved;
                    CheckBackup(!state.IsCurrent(doc), "paragraph change did not invalidate export");
                    return Task.CompletedTask;
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
            RunBackupTest("Word submission inspection reads field results without changing the manuscript or review state", root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    word.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    doc = word.Documents.Add();
                    doc.TrackRevisions = false;
                    const string source = "Visible body.\rDRAFT_PRIVATE\rPRIVATE_CONTACT@example.org\rField: \rReferences\rPublic citation 2026.";
                    doc.Content.Text = source;
                    int insertion = source.IndexOf("\rReferences", StringComparison.Ordinal);
                    var field = doc.Fields.Add(doc.Range(insertion, insertion), Word.WdFieldType.wdFieldQuote,
                        "\"RESULT_TOKEN\"", false);
                    field.Update();
                    int hidden = source.IndexOf("DRAFT_PRIVATE", StringComparison.Ordinal);
                    doc.Range(hidden, hidden + "DRAFT_PRIVATE".Length).Font.Hidden = -1;
                    doc.Sections[1].Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "HEADER_PRIVATE";
                    doc.SaveAs2(Path.Combine(root, "submission.docx"), Word.WdSaveFormat.wdFormatXMLDocument,
                        AddToRecentFiles: false);

                    string marker = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), "keyword");
                    const string author = "mg_sub_author";
                    bool? PrivacyFlag()
                    {
                        try { return doc.RemovePersonalInformation; }
                        catch (COMException) { return null; }
                    }
                    byte[] FileDigest()
                    {
                        using (var file = new FileStream(doc.FullName, FileMode.Open, FileAccess.Read,
                            FileShare.ReadWrite | FileShare.Delete))
                        using (var hash = System.Security.Cryptography.SHA256.Create()) return hash.ComputeHash(file);
                    }
                    void Verify(bool clean, bool tracking)
                    {
                        var before = doc.Content.Duplicate;
                        var retrieval = before.TextRetrievalMode;
                        retrieval.IncludeFieldCodes = true;
                        retrieval.IncludeHiddenText = true;
                        string raw = before.Text;
                        string code = field.Code.Text, result = field.Result.Text;
                        string original = doc.Content.Text;
                        int start = word.Selection.Start, end = word.Selection.End;
                        var story = word.Selection.StoryType;
                        var view = word.ActiveWindow.View;
                        bool codes = view.ShowFieldCodes, hiddenText = view.ShowHiddenText;
                        bool showChanges = view.ShowRevisionsAndComments;
                        int revisions = doc.Revisions.Count, comments = doc.Comments.Count;
                        string revision = revisions == 0 ? null : doc.Revisions[1].Range.Text;
                        string comment = comments == 0 ? null : doc.Comments[1].Range.Text;
                        string scope = comments == 0 ? null : doc.Comments[1].Scope.Text;
                        bool saved = doc.Saved;
                        CheckBackup(result == "RESULT_TOKEN" && raw.Contains("DRAFT_PRIVATE") &&
                            code.IndexOf("QUOTE", StringComparison.OrdinalIgnoreCase) >= 0 &&
                            saved == clean && doc.TrackRevisions == tracking &&
                            (clean ? revisions == 0 && comments == 0 : revisions > 0 && comments == 1), "fixture state");

                        int bookmarks = doc.Bookmarks.Count;
                        bool showHidden = doc.Bookmarks.ShowHidden;
                        bool? privacy = PrivacyFlag();
                        byte[] digest = FileDigest();
                        var rows = SubmissionHost.Inspect(doc, out var text);
                        var blind = SubmissionHost.Inspect(doc, out string blindText, true);
                        var signals = SubmissionHost.InspectBlindText(blindText);
                        var observed = rows.Single(r => r.Title == SubmissionHost.BodyTitle);
                        CheckBackup(observed.Detail.Contains("段落 " + doc.Paragraphs.Count) &&
                            observed.Detail.Contains("表格 " + doc.Tables.Count), "Word structure totals lost");
                        var captured = new SubmissionHost.ExportState();
                        SubmissionHost.Capture(doc, out _, false, out _, true, captured);
                        CheckBackup(captured.IsCurrent(doc) && captured.Tables == doc.Tables.Count &&
                            captured.Paragraphs == doc.Paragraphs.Count, "missing live structure guards");
                        captured.Tables++;
                        CheckBackup(!captured.IsCurrent(doc), "stale table count authorized export");
                        CheckBackup(rows.All(r => r.Title != SubmissionHost.IdentityTitle &&
                            r.Title != SubmissionHost.PrivacyTitle) && blindText == text &&
                            blind.Count(r => r.Title == SubmissionHost.IdentityTitle) == 1 &&
                            blind.Count(r => r.Title == SubmissionHost.PrivacyTitle) == 1 &&
                            blind.All(r => r.Title != SubmissionHost.EmailTitle) &&
                            signals.Any(r => r.Title == SubmissionHost.EmailTitle) &&
                            blind.Concat(signals).All(r => r.Target == null && !r.Detail.Contains("PRIVATE") &&
                                !r.Title.Contains("PRIVATE") && !r.Detail.Contains("example.org")),
                            "blind mode exposed identifiers, ran text checks on the STA or changed the text projection");
                        CheckBackup(clean || blind.Single(r => r.Title == SubmissionHost.IdentityTitle).Level ==
                            SubmissionLevel.Unknown, "dirty document inspected against stale on-disk metadata");
                        CheckBackup(privacy == PrivacyFlag() && digest.SequenceEqual(FileDigest()),
                            "blind check changed the privacy setting or saved package");
                        SubmissionCheck Row(string title) => rows.Single(r => r.Title == title);
                        CheckBackup(Row(SubmissionHost.BookmarkTitle).Level ==
                            (clean ? SubmissionLevel.Info : SubmissionLevel.Attention) &&
                            doc.Bookmarks.Count == bookmarks && doc.Bookmarks.ShowHidden == showHidden &&
                            (clean || (doc.Bookmarks.Exists(marker) && doc.Bookmarks.Exists(author) &&
                                doc.Bookmarks[marker].Range.Shading.BackgroundPatternColor == Word.WdColor.wdColorRed)),
                            "submission check missed, deleted or changed a bookmark or shade");
                        CheckBackup(text != null && text.Contains("Visible body.") && text.Contains("RESULT_TOKEN") &&
                            text.Contains("References\rPublic citation 2026.") && !text.Contains("DRAFT_PRIVATE") &&
                            !text.Contains("HEADER_PRIVATE") && !text.Contains("PRIVATE_REVIEW") &&
                            text.IndexOf("QUOTE", StringComparison.OrdinalIgnoreCase) < 0 &&
                            text.IndexOfAny(new[] { '\u0013', '\u0014', '\u0015' }) < 0, "field, hidden text or story scope");
                        CheckBackup(Row(SubmissionHost.SavedTitle).Level == (saved ? SubmissionLevel.Info : SubmissionLevel.Review) &&
                            Row(SubmissionHost.TrackingTitle).Level == (tracking ? SubmissionLevel.Review : SubmissionLevel.Info) &&
                            Row(SubmissionHost.RevisionTitle).Level == (clean ? SubmissionLevel.Info : SubmissionLevel.Attention) &&
                            Row(SubmissionHost.CommentTitle).Level == (clean ? SubmissionLevel.Info : SubmissionLevel.Attention) &&
                            Row(SubmissionHost.RevisionTitle).Detail.Contains(revisions.ToString()) &&
                            Row(SubmissionHost.CommentTitle).Detail.Contains(comments.ToString()), "incorrect Word status");
                        CheckBackup(doc.Saved == saved && doc.Content.Text == original && raw == before.Text &&
                            retrieval.IncludeFieldCodes && retrieval.IncludeHiddenText && doc.Fields.Count == 1 &&
                            field.Code.Text == code && field.Result.Text == result, "document text, field or retrieval changed");
                        CheckBackup(word.Selection.Start == start && word.Selection.End == end && word.Selection.StoryType == story &&
                            view.ShowFieldCodes == codes && view.ShowHiddenText == hiddenText &&
                            view.ShowRevisionsAndComments == showChanges, "selection or window changed");
                        CheckBackup(doc.TrackRevisions == tracking && doc.Revisions.Count == revisions &&
                            doc.Comments.Count == comments && (revisions == 0 || doc.Revisions[1].Range.Text == revision) &&
                            (comments == 0 || (doc.Comments[1].Range.Text == comment && doc.Comments[1].Scope.Text == scope)),
                            "tracked edits or comments changed");
                    }

                    doc.Range(0, 7).Select();
                    Verify(true, false);
                    doc.Bookmarks.Add(author, doc.Range(0, 7));
                    doc.Bookmarks.Add(marker, doc.Range(8, 12));
                    doc.Range(8, 12).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    doc.TrackRevisions = true;
                    doc.Range(0, 0).InsertBefore("Pending edit. ");
                    doc.Comments.Add(doc.Range(0, 7), "PRIVATE_REVIEW");
                    doc.Range(1, 5).Select();
                    Verify(false, true);
                    // Turning tracking off must not conceal pending revisions.
                    doc.TrackRevisions = false;
                    Verify(false, false);
                    return Task.CompletedTask;
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}

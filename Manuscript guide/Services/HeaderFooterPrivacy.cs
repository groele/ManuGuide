using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    // Examine standard saved parts only. Never resolve a relationship or return its target.
    internal static class HeaderFooterPrivacy
    {
        private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string Strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        private const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string StrictOffice = "http://purl.oclc.org/ooxml/officeDocument/relationships";
        private const string Rels = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string StrictRels = "http://purl.oclc.org/ooxml/package/relationships";
        private const int PartLimit = 1024 * 1024, TotalLimit = 4 * PartLimit, FileLimit = 64;
        private static readonly Regex PersonalField = new Regex(
            @"^\s*(?:AUTHOR|LASTSAVEDBY|USERNAME|USERINITIALS|USERADDRESS|FILENAME|DOCPROPERTY\s+""?(?:AUTHOR|LASTSAVEDBY|LAST\s+SAVED\s+BY|COMPANY|MANAGER|作者|上次保存者)""?)(?=\s|\\|$)",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromMilliseconds(100));

        private sealed class Signals
        {
            internal bool Email, Orcid, Author, Field, LocalPath, RevisionAuthor, Partial;
            // Relationship IDs are local to one part. The same rId in a different
            // header cannot account for a missing or damaged link.
            private readonly HashSet<string> referenced = new HashSet<string>(StringComparer.Ordinal);
            private readonly HashSet<string> present = new HashSet<string>(StringComparer.Ordinal);
            private int links;

            internal void Link(string part, string id, bool target)
            {
                if (++links > 4096 || string.IsNullOrWhiteSpace(id) || id.Length > 256)
                    throw new InvalidDataException();
                string key = part + "\0" + id;
                if (!target) referenced.Add(key);
                else if (!present.Add(key)) Partial = true;
            }

            internal void InspectText(string text, CancellationToken token)
            {
                if (string.IsNullOrWhiteSpace(text)) return;
                foreach (var row in SubmissionBlind.InspectStory(text, token))
                {
                    if (row.RuleId == "blind.email") Email = true;
                    else if (row.RuleId == "blind.orcid") Orcid = true;
                    else if (row.RuleId == "blind.affiliation") Author = true;
                    else if (row.Level == SubmissionLevel.Unknown) Partial = true;
                }
            }

            internal void InspectLink(string target, CancellationToken token)
            {
                if (string.IsNullOrWhiteSpace(target) || target.Length > 4096) { Partial = true; return; }
                if (target.IndexOf("mailto:", StringComparison.OrdinalIgnoreCase) >= 0) Email = true;
                if (target.IndexOf("orcid.org/", StringComparison.OrdinalIgnoreCase) >= 0)
                    InspectText(target, token);
                if (target.IndexOf("file:", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    target.StartsWith(@"\\", StringComparison.Ordinal)) LocalPath = true;
            }

            internal void InspectField(string value, CancellationToken token)
            {
                if (string.IsNullOrWhiteSpace(value)) return;
                if (value.Length > 4096) { Partial = true; return; }
                if (PersonalField.IsMatch(value)) Field = true;
                if (value.IndexOf("HYPERLINK", StringComparison.OrdinalIgnoreCase) >= 0) InspectLink(value, token);
            }

            internal void AppendTo(List<PackageFinding> rows, string location)
            {
                var items = new List<string>();
                if (Email) items.Add("邮箱或邮件链接");
                if (Orcid) items.Add("ORCID");
                if (Author) items.Add("署名或单位");
                if (Field) items.Add("可能显示身份或文件名的域");
                if (LocalPath) items.Add("本地或网络路径链接");
                if (RevisionAuthor) items.Add("修订作者记录");
                if (items.Count > 0)
                    rows.Add(new PackageFinding("Review", location + "身份线索",
                        "发现" + string.Join("、", items) + "。请核对各节的首页、奇偶页、链接及域结果。域指令不代表已显示姓名。"));
                if (Partial || !referenced.IsSubsetOf(present))
                    rows.Add(new PackageFinding("Unknown", location + "核验范围",
                        "部分内容或链接无法完整核验，请在 Word 中逐节检查。"));
            }
        }

        // Resolve only identifiers against parts already inspected in this ZIP.
        // Never use a document-supplied path for file or network access.
        internal sealed class SectionLinks
        {
            private readonly HashSet<string> headers = new HashSet<string>(StringComparer.Ordinal);
            private readonly HashSet<string> footers = new HashSet<string>(StringComparer.Ordinal);
            private bool invalid;

            internal void Observe(XmlReader reader)
            {
                if (reader.NodeType != XmlNodeType.Element ||
                    (reader.LocalName != "headerReference" && reader.LocalName != "footerReference") ||
                    (reader.NamespaceURI != W && reader.NamespaceURI != Strict)) return;
                var id = reader.GetAttribute("id", Office) ?? reader.GetAttribute("id", StrictOffice);
                if (string.IsNullOrWhiteSpace(id) || id.Length > 256 || headers.Count + footers.Count >= 4096)
                    invalid = true;
                else (reader.LocalName == "headerReference" ? headers : footers).Add(id);
            }

            internal bool Complete(ZipArchiveEntry entry, HashSet<string> names, CancellationToken token)
            {
                if (invalid) return false;
                if (headers.Count + footers.Count == 0) return true;
                if (entry == null || entry.Length > PartLimit) return false;
                var ids = new HashSet<string>(StringComparer.Ordinal);
                try
                {
                    using (var stream = entry.Open())
                    using (var xml = XmlReader.Create(stream, ReaderSettings(entry)))
                    {
                        xml.MoveToContent();
                        string ns = xml.NamespaceURI;
                        if (xml.LocalName != "Relationships" || ns != Rels && ns != StrictRels) return false;
                        while (xml.Read())
                        {
                            token.ThrowIfCancellationRequested();
                            if (xml.NodeType != XmlNodeType.Element) continue;
                            if (xml.Depth != 1 || xml.NamespaceURI != ns || xml.LocalName != "Relationship") return false;
                            string id = xml.GetAttribute("Id");
                            if (string.IsNullOrWhiteSpace(id) || id.Length > 256 || !ids.Add(id)) return false;
                            bool header = headers.Contains(id);
                            if (!header && !footers.Contains(id)) continue;
                            string kind = header ? "header" : "footer";
                            string type = xml.GetAttribute("Type");
                            string target = xml.GetAttribute("Target") ?? "";
                            string mode = xml.GetAttribute("TargetMode") ?? "Internal";
                            if (mode != "Internal" || type != Office + "/" + kind && type != StrictOffice + "/" + kind) return false;
                            if (target.StartsWith("/word/", StringComparison.OrdinalIgnoreCase)) target = target.Substring(6);
                            if (target.StartsWith("./", StringComparison.Ordinal)) target = target.Substring(2);
                            if (!target.StartsWith(kind, StringComparison.OrdinalIgnoreCase) ||
                                !names.Contains("word/" + target)) return false;
                            (header ? headers : footers).Remove(id);
                        }
                    }
                    return headers.Count + footers.Count == 0;
                }
                catch (Exception error) when (Unreadable(error)) { return false; }
            }
        }

        private static bool Unreadable(Exception error) => error is InvalidDataException || error is IOException ||
            error is XmlException || error is NotSupportedException || error is ArgumentException || error is RegexMatchTimeoutException;

        private static XmlReaderSettings ReaderSettings(ZipArchiveEntry entry) => new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
            MaxCharactersInDocument = Math.Max(1, entry.Length), IgnoreComments = true, IgnoreProcessingInstructions = true
        };

        internal static List<PackageFinding> Inspect(ZipArchive zip, CancellationToken token, SectionLinks sections = null)
        {
            token.ThrowIfCancellationRequested();
            var rows = new List<PackageFinding>();
            var header = new Signals();
            var footer = new Signals();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int remaining = TotalLimit;
            ZipArchiveEntry relationships = null;
            bool duplicate = false;
            foreach (var entry in zip.Entries)
            {
                token.ThrowIfCancellationRequested();
                string path = entry.FullName;
                if (string.Equals(path, "word/_rels/document.xml.rels", StringComparison.OrdinalIgnoreCase))
                {
                    if (relationships != null) duplicate = true;
                    relationships = entry;
                    continue;
                }
                bool links = path.StartsWith("word/_rels/", StringComparison.OrdinalIgnoreCase);
                string prefix = links ? "word/_rels/" : "word/";
                if (!path.EndsWith(links ? ".xml.rels" : ".xml", StringComparison.OrdinalIgnoreCase)) continue;
                bool isHeader = path.StartsWith(prefix + "header", StringComparison.OrdinalIgnoreCase);
                if (!isHeader && !path.StartsWith(prefix + "footer", StringComparison.OrdinalIgnoreCase)) continue;
                var signals = isHeader ? header : footer;
                if (path.Length > 256 || names.Count >= FileLimit || !names.Add(path) || path.IndexOf('/', prefix.Length) >= 0 ||
                    entry.Length > PartLimit || entry.Length > remaining)
                {
                    signals.Partial = true;
                    continue;
                }
                remaining -= (int)entry.Length;
                try
                {
                    var options = ReaderSettings(entry);
                    using (var stream = entry.Open())
                    using (var xml = XmlReader.Create(stream, options))
                    {
                        xml.MoveToContent();
                        string part = path.Substring(prefix.Length, path.Length - prefix.Length - (links ? 5 : 0)).ToUpperInvariant();
                        if (links) ReadLinks(xml, part, signals, token);
                        else ReadStory(xml, part, isHeader ? "hdr" : "ftr", signals, token);
                    }
                }
                catch (Exception error) when (Unreadable(error))
                {
                    signals.Partial = true;
                }
            }

            if (sections != null && (duplicate || !sections.Complete(relationships, names, token)))
                rows.Add(new PackageFinding("Unknown", "页眉页脚引用",
                    "分节引用与已读取的页眉页脚不匹配。请在 Word 中检查各节、首页及奇偶页。"));
            header.AppendTo(rows, "页眉");
            footer.AppendTo(rows, "页脚");
            if (rows.Count == 0)
                rows.Add(new PackageFinding("Info", "页眉页脚范围", names.Count == 0
                    ? "未发现常规页眉页脚部件。请另查非标准内容和图片。"
                    : "常规页眉页脚中未检出所查线索。请另查图片、姓名及动态域的显示内容。"));
            return rows;
        }

        private static void ReadLinks(XmlReader xml, string part, Signals signals, CancellationToken token)
        {
            string ns = xml.NamespaceURI;
            if (xml.LocalName != "Relationships" || ns != Rels && ns != StrictRels) throw new InvalidDataException();
            while (xml.Read())
            {
                token.ThrowIfCancellationRequested();
                if (xml.Depth > 32) throw new InvalidDataException();
                if (xml.NodeType != XmlNodeType.Element) continue;
                if (xml.NamespaceURI != ns || xml.LocalName != "Relationship") { signals.Partial = true; continue; }
                if ((xml.GetAttribute("Type") ?? "").EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase))
                {
                    signals.InspectLink(xml.GetAttribute("Target"), token);
                    signals.Link(part, xml.GetAttribute("Id"), true);
                }
            }
        }

        private static void ReadStory(XmlReader xml, string part, string root, Signals signals, CancellationToken token)
        {
            string ns = xml.NamespaceURI;
            if (xml.LocalName != root || ns != W && ns != Strict) throw new InvalidDataException();
            var text = new StringBuilder();
            var code = new StringBuilder();
            // A field code and visible text can both span multiple runs. They must
            // never complete one another's address or bridge independent paragraphs.
            void Separate()
            {
                if (code.Length > 0) { signals.InspectField(code.ToString(), token); code.Clear(); }
                if (text.Length > 0 && text[text.Length - 1] != '\n') text.Append('\n');
            }
            StringBuilder collecting = null;
            while (xml.Read())
            {
                token.ThrowIfCancellationRequested();
                if (xml.Depth > 96) throw new InvalidDataException();
                if (collecting != null)
                {
                    if (xml.NodeType == XmlNodeType.EndElement) collecting = null;
                    else if (xml.NodeType == XmlNodeType.Element) throw new InvalidDataException();
                    else collecting.Append(xml.Value);
                    continue;
                }
                if (xml.NodeType != XmlNodeType.Element) continue;
                if (xml.NamespaceURI != ns)
                {
                    if (xml.LocalName == "AlternateContent") { Separate(); signals.Partial = true; }
                    continue;
                }
                switch (xml.LocalName)
                {
                    case "ins": case "moveTo": case "rPrChange": case "pPrChange": case "sectPrChange":
                        if (!string.IsNullOrWhiteSpace(xml.GetAttribute("author", ns)))
                            signals.RevisionAuthor = true;
                        break;
                    case "del": case "moveFrom":
                        if (!string.IsNullOrWhiteSpace(xml.GetAttribute("author", ns)))
                            signals.RevisionAuthor = true;
                        Separate();
                        break;
                    case "p": case "tab": case "br": case "cr": case "fldChar":
                        Separate();
                        break;
                    case "hyperlink":
                        var id = xml.GetAttribute("id", Office) ?? xml.GetAttribute("id", StrictOffice);
                        if (id != null) signals.Link(part, id, false);
                        break;
                    case "fldSimple":
                        Separate();
                        signals.InspectField(xml.GetAttribute("instr", ns), token);
                        break;
                    case "altChunk": case "subDoc":
                        Separate();
                        signals.Partial = true;
                        break;
                    case "t": case "delText":
                        if (code.Length > 0) Separate();
                        if (!xml.IsEmptyElement) collecting = text;
                        break;
                    case "instrText": case "delInstrText":
                        if (code.Length == 0) Separate();
                        if (!xml.IsEmptyElement) collecting = code;
                        break;
                }
            }
            Separate();
            signals.InspectText(text.ToString(), token);
        }
    }
}

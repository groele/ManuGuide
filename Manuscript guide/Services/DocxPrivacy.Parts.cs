using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    internal static partial class DocxPrivacy
    {
        private static void InspectSettings(Part settings, Part rels, List<PackageFinding> results, CancellationToken token)
        {
            var items = new List<string>();
            bool uncertain = settings.Uncertain || rels.Uncertain;
            if (settings.Entry != null && !settings.Uncertain)
            {
                try
                {
                    bool docVars = false, mailMerge = false;
                    Scan(settings.Entry, 512 * 1024, token, (node, ns) =>
                    {
                        if (node.Depth == 0) Require(node.LocalName == "settings" && (ns == Word || ns == Strict));
                        if (node.NodeType != XmlNodeType.Element || node.NamespaceURI != ns) return;
                        if (node.LocalName == "docVar") docVars = true;
                        else if (node.LocalName == "mailMerge") mailMerge = true;
                    });
                    if (docVars) items.Add("文档变量(docVars，常含文献库或插件路径)");
                    if (mailMerge) items.Add("邮件合并配置");
                }
                catch (Exception error) when (Unreadable(error)) { uncertain = true; }
            }
            if (rels.Entry != null && !rels.Uncertain)
            {
                try
                {
                    bool attachedTemplate = false;
                    Scan(rels.Entry, 128 * 1024, token, (node, ns) =>
                    {
                        if (node.Depth == 0) Require(node.LocalName == "Relationships" && (ns == Rels || ns == StrictRels));
                        if (node.Depth != 1 || node.NodeType != XmlNodeType.Element || node.LocalName != "Relationship") return;
                        string type = node.GetAttribute("Type") ?? "";
                        if (type.EndsWith("/attachedTemplate", StringComparison.OrdinalIgnoreCase))
                            attachedTemplate = true;
                    });
                    if (attachedTemplate) items.Add("附加模板路径(attachedTemplate)");
                }
                catch (Exception error) when (Unreadable(error)) { uncertain = true; }
            }
            if (items.Count > 0)
                results.Add(new PackageFinding("Review", SettingsTitle,
                    "文档设置中发现 " + string.Join("、", items) + "。请核对是否泄露本机路径或个人信息。"));
            if (uncertain)
                results.Add(new PackageFinding("Unknown", SettingsTitle,
                    "文档设置或模板关系部件无法完整读取，请在 Word 中复核。"));
        }

        private static void InspectNotes(Part[] parts, List<PackageFinding> results, CancellationToken token)
        {
            bool email = false, orcid = false, author = false, revAuthor = false, uncertain = false;
            foreach (var part in parts)
            {
                if (part.Uncertain) { uncertain = true; continue; }
                if (part.Entry == null) continue;
                try
                {
                    var text = new System.Text.StringBuilder();
                    int skipDepth = -1;
                    bool collecting = false;
                    Scan(part.Entry, 2 * 1024 * 1024, token, (node, ns) =>
                    {
                        if (node.Depth == 0)
                            Require((node.LocalName == "footnotes" || node.LocalName == "endnotes") && (ns == Word || ns == Strict));
                        if (skipDepth >= 0)
                        {
                            if (node.NodeType == XmlNodeType.EndElement && node.Depth == skipDepth) skipDepth = -1;
                            return;
                        }
                        if (collecting)
                        {
                            if (node.NodeType == XmlNodeType.EndElement) collecting = false;
                            else if (node.NodeType == XmlNodeType.Text || node.NodeType == XmlNodeType.CDATA) text.Append(node.Value);
                            return;
                        }
                        if (node.NodeType != XmlNodeType.Element || node.NamespaceURI != ns) return;
                        if ((node.LocalName == "footnote" || node.LocalName == "endnote"))
                        {
                            string kind = node.GetAttribute("type", ns);
                            if ((Same(kind, "separator") || Same(kind, "continuationSeparator")) && !node.IsEmptyElement)
                                skipDepth = node.Depth;
                            return;
                        }
                        if (node.LocalName == "ins" || node.LocalName == "del" || node.LocalName == "moveFrom" ||
                            node.LocalName == "moveTo" || node.LocalName == "rPrChange" || node.LocalName == "pPrChange")
                        {
                            if (!string.IsNullOrWhiteSpace(node.GetAttribute("author", ns))) revAuthor = true;
                        }
                        if (node.LocalName == "p" || node.LocalName == "br" || node.LocalName == "cr")
                        {
                            if (text.Length > 0 && text[text.Length - 1] != '\n') text.Append('\n');
                        }
                        else if ((node.LocalName == "t" || node.LocalName == "delText") && !node.IsEmptyElement)
                        {
                            collecting = true;
                        }
                    });
                    if (text.Length > 0)
                    {
                        foreach (var row in SubmissionBlind.InspectStory(text.ToString(), token))
                        {
                            if (row.RuleId == "blind.email") email = true;
                            else if (row.RuleId == "blind.orcid") orcid = true;
                            else if (row.RuleId == "blind.affiliation") author = true;
                            else if (row.Level == SubmissionLevel.Unknown) uncertain = true;
                        }
                    }
                }
                catch (Exception error) when (Unreadable(error)) { uncertain = true; }
            }
            var clues = new List<string>();
            if (email) clues.Add("邮箱");
            if (orcid) clues.Add("ORCID");
            if (author) clues.Add("署名或单位");
            if (revAuthor) clues.Add("修订作者");
            if (clues.Count > 0)
                results.Add(new PackageFinding("Review", NotesTitle,
                    "脚注或尾注中发现" + string.Join("、", clues) + "线索。请在 Word 中逐条核对。"));
            if (uncertain)
                results.Add(new PackageFinding("Unknown", NotesTitle,
                    "脚注或尾注部件无法完整读取，请在 Word 中核对。"));
        }

        private static void InspectBodyHyperlinks(Part rels, List<PackageFinding> results, CancellationToken token)
        {
            if (rels.Entry == null && !rels.Uncertain) return;
            if (rels.Uncertain) { results.Add(Unknown(rels)); return; }
            try
            {
                bool mailto = false, orcid = false, localFile = false;
                Scan(rels.Entry, 1024 * 1024, token, (node, ns) =>
                {
                    if (node.Depth == 0) Require(node.LocalName == "Relationships" && (ns == Rels || ns == StrictRels));
                    if (node.Depth != 1 || node.NodeType != XmlNodeType.Element || node.LocalName != "Relationship") return;
                    if (!(node.GetAttribute("Type") ?? "").EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase)) return;
                    string target = node.GetAttribute("Target") ?? "";
                    if (target.IndexOf("mailto:", StringComparison.OrdinalIgnoreCase) >= 0) mailto = true;
                    if (target.IndexOf("orcid.org/", StringComparison.OrdinalIgnoreCase) >= 0) orcid = true;
                    if (target.StartsWith("file:", StringComparison.OrdinalIgnoreCase) ||
                        target.StartsWith(@"\\", StringComparison.Ordinal)) localFile = true;
                });
                var clues = new List<string>();
                if (mailto) clues.Add("邮件链接(mailto)");
                if (orcid) clues.Add("ORCID 链接");
                if (localFile) clues.Add("本地或网络文件路径链接");
                if (clues.Count > 0)
                    results.Add(new PackageFinding("Review", BodyLinksTitle,
                        "正文超链接关系中发现" + string.Join("、", clues) + "。请核对超链接目标地址。"));
            }
            catch (Exception error) when (Unreadable(error)) { results.Add(Unknown(rels)); }
        }

        private static void InspectTextBoxes(Part document, List<PackageFinding> results, CancellationToken token)
        {
            if (document.Entry == null || document.Uncertain || document.Entry.Length > 16 * 1024 * 1024) return;
            try
            {
                var text = new System.Text.StringBuilder();
                int txbxDepth = -1;
                bool collecting = false;
                using (var stream = document.Entry.Open())
                using (var reader = XmlReader.Create(stream, new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
                    IgnoreComments = true, IgnoreProcessingInstructions = true,
                    MaxCharactersInDocument = Math.Max(1, document.Entry.Length)
                }))
                {
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.Depth > 128) throw new InvalidDataException();
                        if (txbxDepth < 0)
                        {
                            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "txbxContent" && !reader.IsEmptyElement)
                            {
                                txbxDepth = reader.Depth;
                                if (text.Length > 0 && text[text.Length - 1] != '\n') text.Append('\n');
                            }
                            continue;
                        }
                        if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == txbxDepth)
                        {
                            txbxDepth = -1;
                            collecting = false;
                            continue;
                        }
                        if (collecting)
                        {
                            if (reader.NodeType == XmlNodeType.EndElement) collecting = false;
                            else if ((reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.CDATA) && text.Length < 256 * 1024)
                                text.Append(reader.Value);
                            continue;
                        }
                        if (reader.NodeType != XmlNodeType.Element) continue;
                        if (reader.LocalName == "p" || reader.LocalName == "br" || reader.LocalName == "cr")
                        {
                            if (text.Length > 0 && text[text.Length - 1] != '\n') text.Append('\n');
                        }
                        else if ((reader.LocalName == "t" || reader.LocalName == "delText") && !reader.IsEmptyElement)
                            collecting = true;
                    }
                }
                if (text.Length == 0) return;
                bool email = false, orcid = false, author = false;
                foreach (var row in SubmissionBlind.InspectStory(text.ToString(), token))
                {
                    if (row.RuleId == "blind.email") email = true;
                    else if (row.RuleId == "blind.orcid") orcid = true;
                    else if (row.RuleId == "blind.affiliation") author = true;
                }
                var clues = new List<string>();
                if (email) clues.Add("邮箱");
                if (orcid) clues.Add("ORCID");
                if (author) clues.Add("署名或单位");
                if (clues.Count > 0)
                    results.Add(new PackageFinding("Review", TextBoxTitle,
                        "正文文本框中发现" + string.Join("、", clues) + "线索。请在 Word 中核对各文本框及浮动图形。"));
            }
            catch (Exception error) when (Unreadable(error)) { results.Add(Unknown(document)); }
        }

        private static void Require(bool value)
        {
            if (!value) throw new InvalidDataException();
        }

        private static void Scan(ZipArchiveEntry entry, int limit, CancellationToken token, Action<XmlReader, string> inspect)
        {
            Require(entry.Length <= limit && entry.CompressedLength <= limit);
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
                IgnoreComments = true, IgnoreProcessingInstructions = true, IgnoreWhitespace = true,
                MaxCharactersInDocument = limit
            }))
            {
                Require(reader.MoveToContent() == XmlNodeType.Element);
                string ns = reader.NamespaceURI;
                do
                {
                    token.ThrowIfCancellationRequested();
                    Require(reader.Depth <= 128);
                    if (reader.Depth == 1 && (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.CDATA))
                        Require(string.IsNullOrWhiteSpace(reader.Value));
                    inspect(reader, ns);
                } while (reader.Read());
            }
        }
    }
}

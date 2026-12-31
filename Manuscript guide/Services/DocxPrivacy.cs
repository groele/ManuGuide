using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    // Inspect saved parts in the already-open package. No Word objects, relationship
    // targets, property values, comment text or author names leave this reader.
    internal static class DocxPrivacy
    {
        private const string Core = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
        private const string Dublin = "http://purl.org/dc/elements/1.1/";
        private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string Strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        private const string People = "http://schemas.microsoft.com/office/word/2012/wordml";
        private const string Types = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string Rels = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string StrictRels = "http://purl.oclc.org/ooxml/package/relationships";
        private const string PropertiesTitle = "文档作者属性";
        private const string AppPropertiesTitle = "扩展文档属性";
        private const string CustomPropertiesTitle = "自定义文档属性";
        private const string CommentsTitle = "文档批注";
        private const string ExtendedCommentsTitle = "批注扩展记录";
        private const string PeopleTitle = "批注作者记录";
        private const string SettingsTitle = "文档设置与模板线索";
        private const string NotesTitle = "脚注或尾注身份线索";
        private const string BodyLinksTitle = "正文超链接身份线索";
        private const string TextBoxTitle = "文本框身份线索";
        private const string ScopeTitle = "隐私部件范围";

        private sealed class Part
        {
            internal readonly string Path;
            internal readonly string Title;
            internal readonly string Stem;
            internal ZipArchiveEntry Entry;
            internal bool Uncertain;
            internal bool Declared;

            internal Part(string path, string title)
            {
                Path = path;
                Title = title;
                Stem = System.IO.Path.GetFileNameWithoutExtension(path);
            }

            internal void Locate(ZipArchiveEntry entry)
            {
                if (Entry != null) Uncertain = true;
                else Entry = entry;
            }

            internal void Declare(string name)
            {
                if (Declared || !Same(name, "/" + Path) || Entry == null) Uncertain = true;
                Declared = true;
            }
        }

        private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

        internal static List<PackageFinding> Inspect(ZipArchive zip, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var core = new Part("docProps/core.xml", PropertiesTitle);
            var app = new Part("docProps/app.xml", AppPropertiesTitle);
            var custom = new Part("docProps/custom.xml", CustomPropertiesTitle);
            var comments = new Part("word/comments.xml", CommentsTitle);
            var commentsExt = new Part("word/commentsExtended.xml", ExtendedCommentsTitle);
            var commentsIds = new Part("word/commentsIds.xml", ExtendedCommentsTitle);
            var commentsExtensible = new Part("word/commentsExtensible.xml", ExtendedCommentsTitle);
            var people = new Part("word/people.xml", PeopleTitle);
            var settings = new Part("word/settings.xml", SettingsTitle);
            var settingsRels = new Part("word/_rels/settings.xml.rels", SettingsTitle);
            var footnotes = new Part("word/footnotes.xml", NotesTitle);
            var endnotes = new Part("word/endnotes.xml", NotesTitle);
            var documentRels = new Part("word/_rels/document.xml.rels", BodyLinksTitle);
            var document = new Part("word/document.xml", TextBoxTitle);
            var types = new Part("[Content_Types].xml", ScopeTitle);
            var parts = new[] { core, comments, people, types };
            var extraParts = new[] { app, custom, commentsExt, commentsIds, commentsExtensible,
                settings, settingsRels, footnotes, endnotes, documentRels, document };
            foreach (var entry in zip.Entries)
            {
                token.ThrowIfCancellationRequested();
                string path = entry.FullName;
                string leaf = path.Substring(Math.Max(path.LastIndexOf('/'), path.LastIndexOf('\\')) + 1);
                bool matchedExtra = false;
                foreach (var extra in extraParts)
                {
                    if (Same(path, extra.Path))
                    {
                        extra.Locate(entry);
                        matchedExtra = true;
                    }
                }
                foreach (var part in parts)
                {
                    if (Same(path, part.Path)) part.Locate(entry);
                    else if (!matchedExtra && part != types && AlternateName(leaf, part.Stem)) part.Uncertain = true;
                }
            }
            var results = new List<PackageFinding>(8);
            // A custom location may still be declared in a valid OPC package. Never
            // open a target supplied by XML. Record the coverage gap independently.
            if (types.Entry != null && !types.Uncertain)
            {
                try
                {
                    Scan(types.Entry, 512 * 1024, token, (node, ns) =>
                    {
                        if (node.Depth == 0) Require(node.LocalName == "Types" && ns == Types);
                        if (node.Depth != 1 || node.NodeType != XmlNodeType.Element ||
                            node.LocalName != "Override" || node.NamespaceURI != Types) return;
                        string mime = node.GetAttribute("ContentType");
                        string name = node.GetAttribute("PartName");
                        if (Same(mime, "application/vnd.openxmlformats-package.core-properties+xml")) core.Declare(name);
                        if (Same(mime, "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")) comments.Declare(name);
                        if (Same(mime, "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml")) people.Declare(name);
                    });
                }
                catch (Exception error) when (Unreadable(error)) { types.Uncertain = true; }
            }
            if (types.Uncertain) results.Add(Unknown(types));
            foreach (var part in new[] { core, comments, people })
            {
                token.ThrowIfCancellationRequested();
                if (part.Entry != null && !part.Uncertain)
                {
                    try
                    {
                        var row = part == core ? ReadProperties(part.Entry, token) :
                            ReadComments(part.Entry, part == people, token);
                        if (row != null) results.Add(row);
                    }
                    catch (Exception error) when (Unreadable(error)) { part.Uncertain = true; }
                }
                if (part.Uncertain) results.Add(Unknown(part));
            }
            InspectAppProperties(app, results, token);
            InspectCustomProperties(custom, results, token);
            InspectExtendedComments(new[] { commentsExt, commentsIds, commentsExtensible }, results, token);
            InspectSettings(settings, settingsRels, results, token);
            InspectNotes(new[] { footnotes, endnotes }, results, token);
            InspectBodyHyperlinks(documentRels, results, token);
            InspectTextBoxes(document, results, token);
            if (results.Count == 0)
                results.Add(new PackageFinding("Info", ScopeTitle,
                    "常规作者及最后保存者字段、扩展属性、批注与批注作者记录、脚注尾注、文本框及正文超链接中未见身份线索。其他个人信息请在 Word 中另行检查。"));
            return results;
        }

        private static bool AlternateName(string leaf, string stem)
        {
            // Orphaned copies can survive a relationship or content-type edit.
            if (!leaf.StartsWith(stem, StringComparison.OrdinalIgnoreCase) ||
                !leaf.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) return false;
            for (int i = stem.Length; i < leaf.Length - 4; ++i)
                if (leaf[i] < '0' || leaf[i] > '9') return false;
            return true;
        }

        private static PackageFinding Unknown(Part part) => new PackageFinding("Unknown", part.Title,
            "部件缺失、位置异常、重复或无法完整读取。请在 Word 中检查投稿副本。");

        private static PackageFinding ReadProperties(ZipArchiveEntry entry, CancellationToken token)
        {
            bool creator = false, editor = false, seenCreator = false, seenEditor = false;
            int field = 0;
            Scan(entry, 64 * 1024, token, (node, ns) =>
            {
                if (node.Depth == 0) Require(node.LocalName == "coreProperties" && ns == Core);
                if (node.Depth == 1)
                {
                    field = 0;
                    if (node.NodeType != XmlNodeType.Element) return;
                    if (node.LocalName == "creator")
                    {
                        Require(node.NamespaceURI == Dublin && !seenCreator);
                        seenCreator = true;
                        field = 1;
                    }
                    if (node.LocalName == "lastModifiedBy")
                    {
                        Require(node.NamespaceURI == Core && !seenEditor);
                        seenEditor = true;
                        field = 2;
                    }
                }
                if (node.Depth < 2 || field == 0) return;
                Require(node.NodeType != XmlNodeType.Element);
                if ((node.NodeType == XmlNodeType.Text || node.NodeType == XmlNodeType.CDATA) &&
                    !string.IsNullOrWhiteSpace(node.Value))
                {
                    if (field == 1) creator = true;
                    else editor = true;
                }
            });
            if (!creator && !editor) return null;
            string fields = creator && editor ? "作者及最后保存者" : creator ? "作者" : "最后保存者";
            return new PackageFinding("Review", PropertiesTitle,
                fields + "字段有内容。请在投稿副本中打开“文件 → 信息 → 检查问题 → 检查文档”，复核个人信息。");
        }

        private static PackageFinding ReadComments(ZipArchiveEntry entry, bool people, CancellationToken token)
        {
            int count = 0, authors = 0;
            Scan(entry, people ? 256 * 1024 : 4 * 1024 * 1024, token, (node, ns) =>
            {
                if (node.Depth == 0)
                    Require(people ? node.LocalName == "people" && ns == People :
                        node.LocalName == "comments" && (ns == Word || ns == Strict));
                if (node.Depth != 1 || node.NodeType != XmlNodeType.Element) return;
                Require(node.NamespaceURI == ns && node.LocalName == (people ? "person" : "comment"));
                ++count;
                if (!string.IsNullOrWhiteSpace(node.GetAttribute("author", ns)) ||
                    !string.IsNullOrWhiteSpace(node.GetAttribute("initials", ns))) ++authors;
            });
            if (count == 0) return null;
            if (people) return new PackageFinding("Review", PeopleTitle,
                $"发现 {count} 条批注人员记录。即使批注已删除，也请复核投稿副本中的个人信息。");
            return new PackageFinding("Review", CommentsTitle,
                $"保存的文件中有 {count} 条批注，其中 {authors} 条含作者或姓名缩写。请检查批注正文和署名。");
        }

        private static void InspectAppProperties(Part part, List<PackageFinding> results, CancellationToken token)
        {
            if (part.Entry == null && !part.Uncertain) return;
            if (part.Uncertain) { results.Add(Unknown(part)); return; }
            try
            {
                var found = new List<string>();
                string current = null;
                Scan(part.Entry, 64 * 1024, token, (node, ns) =>
                {
                    if (node.Depth == 0) Require(node.LocalName == "Properties");
                    if (node.Depth == 1)
                    {
                        current = node.NodeType == XmlNodeType.Element ? node.LocalName : null;
                        return;
                    }
                    if (node.Depth < 2 || current == null) return;
                    if (node.NodeType != XmlNodeType.Text && node.NodeType != XmlNodeType.CDATA) return;
                    string value = (node.Value ?? "").Trim();
                    if (value.Length == 0) return;
                    if (current == "Company" && !found.Contains("单位(Company)")) found.Add("单位(Company)");
                    else if (current == "Manager" && !found.Contains("主管(Manager)")) found.Add("主管(Manager)");
                    else if (current == "HyperlinkBase" && !found.Contains("超链接基准(HyperlinkBase)")) found.Add("超链接基准(HyperlinkBase)");
                    else if (current == "Template" &&
                        !Same(value, "Normal") && !Same(value, "Normal.dotm") && !Same(value, "Normal.dot") &&
                        !found.Contains("模板名(Template)"))
                        found.Add("模板名(Template)");
                });
                if (found.Count > 0)
                    results.Add(new PackageFinding("Review", AppPropertiesTitle,
                        "扩展属性中发现 " + string.Join("、", found) + " 内容。请在 Word 中使用“检查文档”复核。"));
            }
            catch (Exception error) when (Unreadable(error)) { results.Add(Unknown(part)); }
        }

        private static void InspectCustomProperties(Part part, List<PackageFinding> results, CancellationToken token)
        {
            if (part.Entry == null && !part.Uncertain) return;
            if (part.Uncertain) { results.Add(Unknown(part)); return; }
            try
            {
                int count = 0;
                Scan(part.Entry, 128 * 1024, token, (node, ns) =>
                {
                    if (node.Depth == 0) Require(node.LocalName == "Properties");
                    if (node.Depth == 1 && node.NodeType == XmlNodeType.Element && node.LocalName == "property")
                        ++count;
                });
                if (count > 0)
                    results.Add(new PackageFinding("Review", CustomPropertiesTitle,
                        $"发现 {count} 项自定义文档属性（可能包含机构标签、作者或项目元数据）。请在投稿副本中复核。"));
            }
            catch (Exception error) when (Unreadable(error)) { results.Add(Unknown(part)); }
        }

        private static void InspectExtendedComments(Part[] parts, List<PackageFinding> results, CancellationToken token)
        {
            int records = 0;
            bool uncertain = false;
            foreach (var part in parts)
            {
                if (part.Uncertain) { uncertain = true; continue; }
                if (part.Entry == null) continue;
                try
                {
                    Scan(part.Entry, 1024 * 1024, token, (node, ns) =>
                    {
                        if (node.Depth == 1 && node.NodeType == XmlNodeType.Element) ++records;
                    });
                }
                catch (Exception error) when (Unreadable(error)) { uncertain = true; }
            }
            if (records > 0)
                results.Add(new PackageFinding("Review", ExtendedCommentsTitle,
                    $"发现 {records} 条新式批注扩展记录（commentsExtended/Ids/Extensible）。请确认投稿副本已彻底清理批注。"));
            if (uncertain)
                results.Add(new PackageFinding("Unknown", ExtendedCommentsTitle,
                    "批注扩展部件重复或无法完整读取，请在 Word 中复核投稿副本。"));
        }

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

        private static bool Unreadable(Exception error) => error is XmlException || error is IOException ||
            error is InvalidDataException || error is NotSupportedException || error is ArgumentException;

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

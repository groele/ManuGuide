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
        private const string PropertiesTitle = "文档作者属性";
        private const string CommentsTitle = "文档批注";
        private const string PeopleTitle = "批注作者记录";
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
            var comments = new Part("word/comments.xml", CommentsTitle);
            var people = new Part("word/people.xml", PeopleTitle);
            var types = new Part("[Content_Types].xml", ScopeTitle);
            var parts = new[] { core, comments, people, types };
            foreach (var entry in zip.Entries)
            {
                token.ThrowIfCancellationRequested();
                string path = entry.FullName;
                string leaf = path.Substring(Math.Max(path.LastIndexOf('/'), path.LastIndexOf('\\')) + 1);
                foreach (var part in parts)
                {
                    if (Same(path, part.Path)) part.Locate(entry);
                    else if (part != types && AlternateName(leaf, part.Stem)) part.Uncertain = true;
                }
            }
            var results = new List<PackageFinding>(4);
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
            if (results.Count == 0)
                results.Add(new PackageFinding("Info", ScopeTitle,
                    "常规作者及最后保存者字段、批注和批注作者记录中未见内容。其他个人信息请在 Word 中另行检查。"));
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

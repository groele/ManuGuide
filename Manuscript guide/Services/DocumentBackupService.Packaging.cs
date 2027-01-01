using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace Manuscript_guide.Services
{
    internal static partial class DocumentBackupService
    {
        internal static byte[] ComparisonSnapshot(string xml, CancellationToken token)
        {
            using (var stream = new MemoryStream())
            {
                var binaries = WritePackage(xml, stream, token);
                if (stream.Length > ManuscriptVersionStore.MaxDocument)
                    throw new InvalidOperationException("当前稿件超过 64 MiB，无法在面板中比较。");
                stream.Position = 0;
                ValidatePackage(stream, binaries, token);
                return stream.ToArray();
            }
        }

        // Stream each part directly into the ZIP. In particular do not build a second DOM
        // or allocate a decoded copy of every embedded figure alongside Word's BSTR.
        private static Dictionary<string, byte[]> WritePackage(string xml, Stream destination, CancellationToken token)
        {
            XNamespace types = "http://schemas.openxmlformats.org/package/2006/content-types";
            var manifest = new XElement(types + "Types");
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var binaries = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            byte[] buffer = new byte[81920];
            using (var archive = new ZipArchive(destination, ZipArchiveMode.Create, true))
            using (var reader = XmlReader.Create(new StringReader(xml), ReaderSettings()))
            {
                reader.MoveToContent();
                reader.ReadStartElement("package", Pkg);
                while (reader.MoveToContent() == XmlNodeType.Element)
                {
                    token.ThrowIfCancellationRequested();
                    string name = reader.GetAttribute("name", Pkg);
                    string type = reader.GetAttribute("contentType", Pkg);
                    if (!reader.IsStartElement("part", Pkg) || string.IsNullOrEmpty(name) || !name.StartsWith("/", StringComparison.Ordinal) ||
                        string.IsNullOrEmpty(type) || !seen.Add(name) || name.Contains("\\") || name.Contains("//") ||
                        name.Split('/').Any(x => x == ".." || x == ".") || name.Equals("/[Content_Types].xml", StringComparison.OrdinalIgnoreCase) ||
                        name.StartsWith("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("/docMetadata/LabelInfo.xml", StringComparison.OrdinalIgnoreCase) ||
                        name.EndsWith("/vbaProject.bin", StringComparison.OrdinalIgnoreCase) ||
                        type.IndexOf("classificationlabels", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        type.IndexOf("digital-signature", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        type.IndexOf("vbaProject", StringComparison.OrdinalIgnoreCase) >= 0)
                        throw new InvalidDataException("文档快照包含无效或不受支持的部件。");
                    manifest.Add(new XElement(types + "Override", new XAttribute("PartName", name), new XAttribute("ContentType", type)));
                    reader.ReadStartElement("part", Pkg);
                    bool binary = reader.IsStartElement("binaryData", Pkg);
                    if (!binary && type.StartsWith("image/", StringComparison.OrdinalIgnoreCase) &&
                        !type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("文档快照中的图片缺少二进制数据。");
                    var entry = archive.CreateEntry(name.Substring(1), binary ? CompressionLevel.NoCompression : CompressionLevel.Fastest);
                    using (Stream stream = entry.Open())
                    {
                        if (name.Equals("/docProps/app.xml", StringComparison.OrdinalIgnoreCase) ||
                            name.Equals("/docProps/custom.xml", StringComparison.OrdinalIgnoreCase) ||
                            name.Equals("/word/settings.xml", StringComparison.OrdinalIgnoreCase))
                        {
                            reader.ReadStartElement("xmlData", Pkg);
                            reader.MoveToContent();
                            var properties = (XElement)XNode.ReadFrom(reader);
                            CheckExportMetadata(properties);
                            properties.Save(stream, SaveOptions.DisableFormatting);
                            reader.MoveToContent();
                            reader.ReadEndElement();
                        }
                        else if (binary)
                        {
                            using (var digest = SHA256.Create())
                            {
                                int count;
                                long length = 0;
                                while ((count = reader.ReadElementContentAsBase64(buffer, 0, buffer.Length)) != 0)
                                {
                                    token.ThrowIfCancellationRequested();
                                    stream.Write(buffer, 0, count);
                                    digest.TransformBlock(buffer, 0, count, buffer, 0);
                                    length += count;
                                }
                                if (length == 0) throw new InvalidDataException("文档快照包含空的二进制部件。");
                                digest.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                                binaries.Add(name, digest.Hash);
                            }
                        }
                        else
                        {
                            reader.ReadStartElement("xmlData", Pkg);
                            if (reader.MoveToContent() != XmlNodeType.Element) throw new InvalidDataException("快照部件为空。");
                            using (var writer = XmlWriter.Create(stream, new XmlWriterSettings { Indent = false }))
                                writer.WriteNode(reader, true);
                            reader.MoveToContent();
                            reader.ReadEndElement();
                        }
                    }
                    reader.MoveToContent();
                    reader.ReadEndElement();
                }
                reader.ReadEndElement();
                if (reader.MoveToContent() != XmlNodeType.None) throw new InvalidDataException("快照结尾异常。");
                using (Stream stream = archive.CreateEntry("[Content_Types].xml").Open())
                    manifest.Save(stream, SaveOptions.DisableFormatting);
            }
            return binaries;
        }

        private static void CheckExportMetadata(XElement properties)
        {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            foreach (var item in properties.Elements())
            {
                var enforced = (string)item.Attribute(w + "enforcement");
                if ((item.Name.LocalName == "DocSecurity" && item.Value.Trim() != "0") ||
                    (item.Name.LocalName == "property" && ((string)item.Attribute("name") ?? "")
                        .StartsWith("MSIP_Label_", StringComparison.OrdinalIgnoreCase)) ||
                    item.Name == w + "writeProtection" ||
                    (item.Name == w + "documentProtection" && enforced != null &&
                     enforced != "0" && enforced != "false" && enforced != "off"))
                    throw new InvalidDataException("不能为受保护或带敏感度标签的文档导出未加密副本。");
            }
        }

        private static void ValidatePackage(Stream file, Dictionary<string, byte[]> binaries, CancellationToken token)
        {
            using (Package package = Package.Open(file, FileMode.Open, FileAccess.Read))
            {
                var document = package.GetRelationshipsByType(OfficeRel).SingleOrDefault();
                if (document == null || document.TargetMode != TargetMode.Internal)
                    throw new InvalidDataException("备份缺少主文档关系。");
                var main = package.GetPart(PackUriHelper.ResolvePartUri(document.SourceUri, document.TargetUri));
                const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                using (Stream stream = main.GetStream(FileMode.Open, FileAccess.Read))
                using (var reader = XmlReader.Create(stream, ReaderSettings()))
                {
                    if (main.Uri.OriginalString != "/word/document.xml" || main.ContentType != MainType || !reader.IsStartElement("document", word) ||
                        !reader.ReadToDescendant("body", word))
                        throw new InvalidDataException("备份缺少 Word 正文。");
                    const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.NodeType != XmlNodeType.Element || !reader.HasAttributes) continue;
                        // A valid .rels file can still be missing the reference
                        // named by an embedded picture or object in document.xml.
                        string id;
                        switch (reader.LocalName)
                        {
                            case "blip":
                            case "svgBlip":
                                id = reader.GetAttribute("embed", rel);
                                break;
                            case "imagedata":
                            case "OLEObject":
                                id = reader.GetAttribute("id", rel);
                                break;
                            default:
                                continue;
                        }
                        if (id != null && (id.Length == 0 || !main.RelationshipExists(id)))
                            throw new InvalidDataException("备份缺少正文图片或嵌入对象的关联。");
                    }
                }
                CheckTargets(package, package.GetRelationships(), token);
                byte[] buffer = new byte[81920];
                foreach (PackagePart part in package.GetParts())
                {
                    token.ThrowIfCancellationRequested();
                    if (!PackUriHelper.IsRelationshipPartUri(part.Uri))
                        CheckTargets(package, part.GetRelationships(), token);
                    if (!binaries.TryGetValue(part.Uri.OriginalString, out byte[] expected)) continue;
                    using (var input = part.GetStream(FileMode.Open, FileAccess.Read))
                    using (var digest = SHA256.Create())
                    {
                        int count;
                        while ((count = input.Read(buffer, 0, buffer.Length)) != 0)
                        {
                            token.ThrowIfCancellationRequested();
                            digest.TransformBlock(buffer, 0, count, buffer, 0);
                        }
                        digest.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                        if (!digest.Hash.SequenceEqual(expected))
                            throw new InvalidDataException("备份中的图片或嵌入对象未通过内容校验。");
                    }
                    binaries.Remove(part.Uri.OriginalString);
                }
                if (binaries.Count != 0) throw new InvalidDataException("备份缺少图片或嵌入对象。");
            }
        }

        private static void CheckTargets(Package package, IEnumerable<PackageRelationship> relationships, CancellationToken token)
        {
            foreach (var relationship in relationships)
            {
                token.ThrowIfCancellationRequested();
                if (relationship.TargetMode == TargetMode.Internal &&
                    !package.PartExists(PackUriHelper.ResolvePartUri(relationship.SourceUri, relationship.TargetUri)))
                    throw new InvalidDataException("备份中的文档部件不完整。");
            }
        }
    }
}

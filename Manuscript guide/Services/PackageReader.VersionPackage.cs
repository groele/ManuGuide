using System;
using System.Collections.Generic;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    public static partial class PackageReader
    {
        // Versioning preserves every part. Verify the complete file before it can enter
        // history or be restored, without extracting the archive or opening external URIs.
        private static class VersionPackage
        {
            private const string Manifest = "[Content_Types].xml", Root = "_rels/.rels", Main = "word/document.xml";
            private const string PackageNs = "http://schemas.openxmlformats.org/package/2006/";
            private const string StrictNs = "http://purl.oclc.org/ooxml/package/";
            private const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            private const string StrictOffice = "http://purl.oclc.org/ooxml/officeDocument/relationships";
            private const string DocumentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
            private const string RelType = "application/vnd.openxmlformats-package.relationships+xml";
            private const string Missing = "稿件的内部部件、图片或关系缺失，请在 Word 中检查并另存为 DOCX。";
            private const string Macros = "版本管理仅支持无宏的 DOCX 稿件。";
            private const string Broken = "稿件压缩数据不完整或校验失败，请检查原文件。";
            private const int MaxExpanded = 256 * 1024 * 1024, MaxMetadata = 4 * 1024 * 1024;
            private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
            private static readonly uint[] CrcTable = BuildTable();

            internal static HashSet<string> Check(ZipArchive zip, byte[] file, int end, CancellationToken token)
            {
                var entries = new Dictionary<string, ZipArchiveEntry>(Names);
                var paths = new HashSet<string>(Names);
                var scratch = new byte[65536];
                long expanded = 0;
                // .NET Framework ZipArchive does not expose the CRC. Read the bounded central
                // directory in archive order and compare both metadata and uncompressed bytes.
                uint start = BitConverter.ToUInt32(file, end + 16);
                if (BitConverter.ToUInt32(file, end + 4) != 0 ||
                    BitConverter.ToUInt16(file, end + 8) != zip.Entries.Count ||
                    BitConverter.ToUInt16(file, end + 10) != zip.Entries.Count ||
                    (long)start + BitConverter.ToUInt32(file, end + 12) != end) throw new Rejected(Broken);
                int pos = (int)start;
                foreach (var entry in zip.Entries)
                {
                    token.ThrowIfCancellationRequested();
                    if ((expanded += entry.Length) > MaxExpanded) throw new Rejected(TooLarge);
                    bool directory = entry.FullName.EndsWith("/", StringComparison.Ordinal);
                    string name = Part(directory ? entry.FullName.Substring(0, entry.FullName.Length - 1) : entry.FullName);
                    if (!paths.Add(name) || directory && entry.Length != 0) throw new Rejected(InvalidWord);
                    if (Names.Equals(name, Main) && entry.Length > MaxXml ||
                        (Names.Equals(name, Manifest) || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) &&
                        entry.Length > MaxMetadata) throw new Rejected(TooLarge);
                    pos = CheckData(file, pos, end, (int)start, entry, scratch, token);
                    if (directory) continue;
                    if (name.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase)) throw new Rejected(Macros);
                    entries.Add(name, entry);
                }
                if (pos != end || !entries.ContainsKey(Main) || !entries.ContainsKey(Manifest) || !entries.ContainsKey(Root))
                    throw new Rejected(Missing);
                CheckTypes(entries, token);
                var links = new HashSet<string>(StringComparer.Ordinal);
                foreach (var pair in entries)
                    if (pair.Key.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                        CheckRelationships(pair.Key, pair.Value, entries, links, token);
                return links;
            }

            private static uint[] BuildTable()
            {
                var table = new uint[256];
                for (uint i = 0; i < table.Length; i++)
                {
                    uint n = i;
                    for (int bit = 0; bit < 8; bit++) n = (n >> 1) ^ ((n & 1) == 0 ? 0u : 0xedb88320u);
                    table[i] = n;
                }
                return table;
            }

            private static int CheckData(byte[] file, int pos, int end, int start, ZipArchiveEntry entry,
                byte[] buffer, CancellationToken token)
            {
                if (pos > end - 46 || BitConverter.ToUInt32(file, pos) != 0x02014b50) throw new Rejected(Broken);
                int nameLength = BitConverter.ToUInt16(file, pos + 28);
                int next = pos + 46 + nameLength + BitConverter.ToUInt16(file, pos + 30) + BitConverter.ToUInt16(file, pos + 32);
                int local = BitConverter.ToInt32(file, pos + 42);
                if (next > end || nameLength == 0 || nameLength > 4096 || local < 0 || local > start - 30 ||
                    BitConverter.ToUInt32(file, local) != 0x04034b50 ||
                    BitConverter.ToUInt16(file, local + 26) != nameLength ||
                    (file[pos + 8] & 1) != 0 || BitConverter.ToUInt16(file, local + 8) != BitConverter.ToUInt16(file, pos + 10) ||
                    BitConverter.ToUInt32(file, pos + 20) != entry.CompressedLength ||
                    BitConverter.ToUInt32(file, pos + 24) != entry.Length ||
                    local + 30L + nameLength + BitConverter.ToUInt16(file, local + 28) + entry.CompressedLength > start)
                    throw new Rejected(Broken);
                for (int i = 0; i < nameLength; i++)
                    if (file[local + 30 + i] != file[pos + 46 + i]) throw new Rejected(Broken);
                uint expected = BitConverter.ToUInt32(file, pos + 16);
                if ((file[local + 6] & 8) == 0 && BitConverter.ToUInt32(file, local + 14) != expected)
                    throw new Rejected(Broken);
                uint crc = uint.MaxValue;
                long length = 0;
                using (var data = entry.Open())
                {
                    int count;
                    while ((count = data.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        token.ThrowIfCancellationRequested();
                        if ((length += count) > entry.Length) throw new Rejected(Broken);
                        for (int i = 0; i < count; i++) crc = CrcTable[(byte)(crc ^ buffer[i])] ^ (crc >> 8);
                    }
                }
                if (length != entry.Length || ~crc != expected) throw new Rejected(Broken);
                return next;
            }

            private static string Part(string name)
            {
                if (string.IsNullOrEmpty(name) || name.Length > 2048 || name.Contains("//") ||
                    name.StartsWith("/", StringComparison.Ordinal) || name.EndsWith("/", StringComparison.Ordinal))
                    throw new Rejected(InvalidWord);
                var segments = name.Split('/');
                for (int i = 0; i < segments.Length; i++)
                {
                    string value = Uri.UnescapeDataString(segments[i]);
                    if (value == "." || value == ".." || value.IndexOfAny(new[] { '\\', '/', ':', '\0', '?', '#' }) >= 0)
                        throw new Rejected(InvalidWord);
                    segments[i] = value;
                }
                return string.Join("/", segments);
            }

            private static string Resolve(string source, string target)
            {
                int suffix = target.IndexOf('#');
                if (suffix >= 0) target = target.Substring(0, suffix);
                if (target.Length == 0) return source;
                if (target.Length > 2048) throw new Rejected(TooLarge);
                string folder = source.Substring(0, source.LastIndexOf('/') + 1);
                if (target[0] == '/') { target = target.Substring(1); folder = ""; }
                var parts = new List<string>();
                foreach (string segment in target.Split('/'))
                {
                    if (segment == ".") continue;
                    if (segment == "..")
                    {
                        if (parts.Count > 0) parts.RemoveAt(parts.Count - 1);
                        else if (folder.Length != 0) folder = folder.Substring(0, folder.LastIndexOf('/', folder.Length - 2) + 1);
                        else throw new Rejected(InvalidWord);
                    }
                    else parts.Add(Part(segment));
                }
                return folder + string.Join("/", parts);
            }

            private static void Metadata(ZipArchiveEntry entry, string element, string suffix,
                CancellationToken token, Action<XmlReader> inspect)
            {
                if (entry.Length > MaxMetadata) throw new Rejected(TooLarge);
                var settings = new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit,
                    MaxCharactersInDocument = MaxMetadata, IgnoreComments = true, IgnoreProcessingInstructions = true };
                using (var data = entry.Open())
                using (var xml = XmlReader.Create(data, settings))
                {
                    xml.MoveToContent();
                    string ns = xml.NamespaceURI;
                    if (xml.LocalName != element || ns != PackageNs + suffix && ns != StrictNs + suffix)
                        throw new Rejected(InvalidWord);
                    while (xml.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (xml.NodeType == XmlNodeType.Text || xml.NodeType == XmlNodeType.CDATA) throw new Rejected(InvalidWord);
                        if (xml.NodeType != XmlNodeType.Element) continue;
                        if (xml.Depth != 1 || xml.NamespaceURI != ns) throw new Rejected(InvalidWord);
                        inspect(xml);
                    }
                }
            }

            private static string Required(XmlReader reader, string key)
            {
                string value = reader.GetAttribute(key);
                if (string.IsNullOrWhiteSpace(value)) throw new Rejected(InvalidWord);
                return value;
            }

            private static void CheckTypes(Dictionary<string, ZipArchiveEntry> entries, CancellationToken token)
            {
                var types = new Dictionary<string, string>(Names);
                var defaults = new Dictionary<string, string>(Names);
                Metadata(entries[Manifest], "Types", "content-types", token, xml =>
                {
                    string mime = Required(xml, "ContentType");
                    if (xml.LocalName == "Default")
                    {
                        string extension = Required(xml, "Extension");
                        if (defaults.ContainsKey(extension)) throw new Rejected(InvalidWord);
                        defaults.Add(extension, mime);
                    }
                    else if (xml.LocalName == "Override")
                    {
                        string path = Required(xml, "PartName");
                        if (!path.StartsWith("/", StringComparison.Ordinal)) throw new Rejected(InvalidWord);
                        string name = Part(path.Substring(1));
                        if (types.ContainsKey(name)) throw new Rejected(InvalidWord);
                        types.Add(name, mime);
                    }
                    else throw new Rejected(InvalidWord);
                });
                // Word can leave overrides for deleted parts. Only present parts require a matching type.
                foreach (string name in entries.Keys)
                {
                    if (Names.Equals(name, Manifest)) continue;
                    if (!types.TryGetValue(name, out string mime) &&
                        !defaults.TryGetValue(name.Substring(name.LastIndexOf('.') + 1), out mime)) throw new Rejected(Missing);
                    if (mime.IndexOf("vbaProject", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        mime.IndexOf("macroEnabled", StringComparison.OrdinalIgnoreCase) >= 0) throw new Rejected(Macros);
                    if (Names.Equals(name, Main) && !Names.Equals(mime, DocumentType) ||
                        name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && !Names.Equals(mime, RelType))
                        throw new Rejected(InvalidWord);
                }
            }

            private static void CheckRelationships(string path, ZipArchiveEntry entry, Dictionary<string, ZipArchiveEntry> entries,
                HashSet<string> links, CancellationToken token)
            {
                bool root = Names.Equals(path, Root), found = false;
                string source = "";
                if (!root)
                {
                    int index = path.LastIndexOf('/');
                    string owner = path.Substring(index + 1, path.Length - index - 6);
                    string folder = path.Substring(0, index + 1);
                    if (!Names.Equals(folder, "_rels/") && !folder.EndsWith("/_rels/", StringComparison.OrdinalIgnoreCase))
                        throw new Rejected(InvalidWord);
                    source = folder.Substring(0, folder.Length - 6) + owner;
                    if (!entries.ContainsKey(source)) throw new Rejected(Missing);
                }
                var ids = Names.Equals(source, Main) ? links : new HashSet<string>(StringComparer.Ordinal);
                Metadata(entry, "Relationships", "relationships", token, xml =>
                {
                    if (xml.LocalName != "Relationship" || !ids.Add(Required(xml, "Id"))) throw new Rejected(InvalidWord);
                    string type = Required(xml, "Type"), target = Required(xml, "Target");
                    string mode = xml.GetAttribute("TargetMode") ?? "Internal";
                    if (type.EndsWith("/vbaProject", StringComparison.OrdinalIgnoreCase)) throw new Rejected(Macros);
                    bool office = type == Office + "/officeDocument" || type == StrictOffice + "/officeDocument";
                    if (mode == "External" && !office) return;
                    if (mode != "Internal") throw new Rejected(InvalidWord);
                    string part = Resolve(source, target);
                    if (!entries.TryGetValue(part, out var targetEntry) ||
                        targetEntry.Length == 0 && (type.EndsWith("/image", StringComparison.Ordinal) ||
                        type.EndsWith("/audio", StringComparison.Ordinal) || type.EndsWith("/video", StringComparison.Ordinal)))
                        throw new Rejected(Missing);
                    if (!office) return;
                    if (!root || found || !Names.Equals(part, Main)) throw new Rejected(InvalidWord);
                    found = true;
                });
                if (root && !found) throw new Rejected(InvalidWord);
            }

            internal static void CheckLinks(XmlReader xml, HashSet<string> links)
            {
                if (xml.NodeType != XmlNodeType.Element || !xml.HasAttributes) return;
                while (xml.MoveToNextAttribute())
                    if ((xml.NamespaceURI == Office || xml.NamespaceURI == StrictOffice) &&
                        (xml.LocalName == "id" || xml.LocalName == "embed" || xml.LocalName == "link") &&
                        xml.Value.Length != 0 && !links.Contains(xml.Value)) throw new Rejected(Missing);
                xml.MoveToElement();
            }
        }
    }
}

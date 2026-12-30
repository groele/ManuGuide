using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace Manuscript_guide.Services
{
    // Supplement the text alignment only after VersionText has validated both DOCX packages.
    // These are recorded OOXML properties, not a rendering of fonts installed on this PC.
    internal sealed class DocumentFormatComparison
    {
        internal readonly List<ComparisonRow> Formats = new List<ComparisonRow>();
        internal readonly List<ComparisonRow> Pictures = new List<ComparisonRow>();
        internal string Warning { get; private set; }
        private const int Limit = 2000;

        internal static DocumentFormatComparison Compare(byte[] first, byte[] second,
            ManuscriptComparison alignment, CancellationToken token)
        {
            var result = new DocumentFormatComparison();
            if (!alignment.Complete)
            {
                result.Warning = "正文未完整对齐，未比较格式和图片。";
                return result;
            }
            try
            {
                var a = Read(first, token);
                var b = Read(second, token);
                if (alignment.Rows.Count(r => r.Left != null) != a.Count ||
                    alignment.Rows.Count(r => r.Right != null) != b.Count)
                    throw new InvalidDataException();
                foreach (var row in alignment.Rows)
                {
                    token.ThrowIfCancellationRequested();
                    var left = row.Left == null ? null : a[row.LeftNumber - 1];
                    var right = row.Right == null ? null : b[row.RightNumber - 1];
                    if (left != null && right != null)
                    {
                        var old = new StringBuilder();
                        var current = new StringBuilder();
                        foreach (var key in left.Values.Keys.Union(right.Values.Keys))
                        {
                            string x = left.Describe(key, !row.Changed), y = right.Describe(key, !row.Changed);
                            if (x == y) continue;
                            old.AppendLine(key + "  " + x);
                            current.AppendLine(key + "  " + y);
                        }
                        if (old.Length != 0)
                            result.Add(result.Formats, row, old.ToString().TrimEnd(), current.ToString().TrimEnd());
                    }

                    var oldImages = left?.Images;
                    var newImages = right?.Images;
                    int count = Math.Max(oldImages?.Count ?? 0, newImages?.Count ?? 0);
                    for (int i = 0; i < count; i++)
                    {
                        var x = oldImages?.ElementAtOrDefault(i);
                        var y = newImages?.ElementAtOrDefault(i);
                        if (x?.Id == y?.Id && x?.Size == y?.Size) continue;
                        string change = x == null ? "新增图片" : y == null ? "删除图片" :
                            x.Id == y.Id ? "尺寸变化" : x.Size == y.Size ? "内容变化" : "内容和尺寸变化";
                        string Describe(Picture image) => image == null ? "（无图片）" :
                            $"{(image == x ? "原图" : "对照图")} {i + 1} · {change}\n{image.Size} · {image.Type} · {image.Bytes}";
                        result.Add(result.Pictures, row, Describe(x), Describe(y));
                    }
                }
                if (a.Any(l => l.Linked) || b.Any(l => l.Linked))
                    result.Warning = "外链图片未下载，仅比较嵌入图片。";
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is XmlException || ex is IOException ||
                ex is ArgumentException || ex is InvalidOperationException || ex is FormatException)
            {
                result.Formats.Clear();
                result.Pictures.Clear();
                result.Warning = "文档结构复杂或超出限制，格式和图片未完成比较。";
            }
            return result;
        }

        private void Add(List<ComparisonRow> list, ComparisonRow row, string left, string right)
        {
            if (list.Count >= Limit) { Warning = "每类最多显示前 2000 处变化。"; return; }
            list.Add(new ComparisonRow(row.LeftNumber, left, row.RightNumber, right));
        }

        private sealed class Picture
        {
            internal string Id, Size, Type, Bytes;
        }

        private sealed class Line
        {
            internal readonly Dictionary<string, string> Values = new Dictionary<string, string>();
            internal readonly List<Picture> Images = new List<Picture>();
            internal bool Linked;
            private readonly List<KeyValuePair<int, Dictionary<string, string>>> runs =
                new List<KeyValuePair<int, Dictionary<string, string>>>();
            private int length;

            internal void Run(int count, Dictionary<string, string> style)
            {
                if (count == 0) return;
                foreach (var key in style.Keys) Values[key] = style[key];
                runs.Add(new KeyValuePair<int, Dictionary<string, string>>(length, style));
                length += count;
            }

            internal string Describe(string key, bool positions)
            {
                if (!Values.TryGetValue(key, out string value)) return "未指定";
                if (runs.Count == 0 || !runs.Any(p => p.Value.ContainsKey(key))) return value;
                var segments = new List<string>();
                string last = null;
                foreach (var part in runs)
                {
                    string next = part.Value.TryGetValue(key, out var style) ? style : "未指定";
                    if (last == next) continue; // Word often splits an unchanged run when saving.
                    last = next;
                    string offset = positions && part.Key > 0 ? $"第 {part.Key + 1} 字起 " : "";
                    segments.Add(offset + next);
                }
                return string.Join(" / ", segments);
            }
        }

        private static XElement Xml(ZipArchiveEntry entry, int limit, CancellationToken token)
        {
            if (entry == null) return null;
            if (entry.Length > limit) throw new InvalidDataException();
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, new XmlReaderSettings
                { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = limit }))
            {
                int elements = 0;
                while (reader.Read())
                {
                    if ((elements & 1023) == 0) token.ThrowIfCancellationRequested();
                    if (reader.Depth > 128 || (reader.NodeType == XmlNodeType.Element && ++elements > 250000))
                        throw new InvalidDataException();
                }
            }
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, new XmlReaderSettings
                { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = limit }))
                return XElement.Load(reader);
        }

        private static string Value(XElement element, string name = "val") =>
            (string)element?.Attribute(element.Name.Namespace + name);

        private static string Measure(string raw, double divisor, string suffix) =>
            double.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n)
                ? (n / divisor).ToString("0.##", CultureInfo.InvariantCulture) + suffix : raw;

        private static void Properties(XElement root, Dictionary<string, string> values)
        {
            if (root == null) return;
            void Set(string key, string value)
            {
                if (string.IsNullOrEmpty(value)) return;
                if (value.Length > 128) throw new InvalidDataException();
                values[key] = value;
            }
            foreach (var e in root.Elements())
            {
                string val = Value(e);
                switch (e.Name.LocalName)
                {
                    case "rFonts":
                        Set("西文字体", Value(e, "ascii") ?? Value(e, "asciiTheme"));
                        Set("中文字体", Value(e, "eastAsia") ?? Value(e, "eastAsiaTheme"));
                        Set("扩展字符字体", Value(e, "hAnsi") ?? Value(e, "hAnsiTheme"));
                        break;
                    case "sz": Set("字号", Measure(val, 2, " 磅")); break;
                    case "b": case "i":
                        Set(e.Name.LocalName == "b" ? "粗体" : "斜体",
                            val == "0" || val == "false" || val == "off" ? "否" : "是");
                        break;
                    case "u": Set("下划线", val == "single" ? "单线" : val == "none" ? "无" : val); break;
                    case "color": Set("字体颜色", val == "auto" ? "自动" : val); break;
                    case "jc":
                        Set("对齐", val == "center" ? "居中" : val == "both" ? "两端对齐" :
                            val == "left" || val == "start" ? "左对齐" : val == "right" || val == "end" ? "右对齐" :
                            val == "distribute" ? "分散对齐" : val);
                        break;
                    case "spacing":
                        if (root.Name.LocalName == "rPr") { Set("字符间距", Measure(val, 20, " 磅")); break; }
                        Set("段前", Measure(Value(e, "before"), 20, " 磅"));
                        Set("段后", Measure(Value(e, "after"), 20, " 磅"));
                        string rule = Value(e, "lineRule");
                        if (Value(e, "line") != null)
                            Set("行距", rule == "exact" || rule == "atLeast" ?
                                (rule == "exact" ? "固定 " : "最小 ") + Measure(Value(e, "line"), 20, " 磅") :
                                Measure(Value(e, "line"), 240, " 倍"));
                        break;
                    case "ind":
                        Set("左缩进", Measure(Value(e, "left") ?? Value(e, "start"), 20, " 磅"));
                        Set("右缩进", Measure(Value(e, "right") ?? Value(e, "end"), 20, " 磅"));
                        Set("首行缩进", Measure(Value(e, "firstLine"), 20, " 磅"));
                        Set("悬挂缩进", Measure(Value(e, "hanging"), 20, " 磅"));
                        break;
                }
            }
        }

        private static List<Line> Read(byte[] data, CancellationToken token)
        {
            using (var zip = new ZipArchive(new MemoryStream(data, false), ZipArchiveMode.Read))
            {
                var parts = zip.Entries.ToDictionary(p => p.FullName, StringComparer.OrdinalIgnoreCase);
                XElement Part(string name, int limit) => parts.TryGetValue(name, out var part) ? Xml(part, limit, token) : null;
                var doc = Part("word/document.xml", 16 << 20);
                if (doc == null) throw new InvalidDataException();
                XNamespace w = doc.Name.Namespace;
                var styles = Part("word/styles.xml", 4 << 20);
                var map = (styles?.Elements(w + "style") ?? Enumerable.Empty<XElement>())
                    .Where(s => Value(s, "styleId") != null).ToDictionary(s => Value(s, "styleId"));
                var normal = map.Values.FirstOrDefault(s => Value(s, "type") == "paragraph" &&
                    (Value(s, "default") == "1" || Value(s, "default") == "true"));
                var defaults = styles?.Element(w + "docDefaults");
                var rels = (Part("word/_rels/document.xml.rels", 4 << 20)?.Elements() ?? Enumerable.Empty<XElement>())
                    .Where(r => (string)r.Attribute("Id") != null && (string)r.Attribute("TargetMode") != "External" &&
                        ((string)r.Attribute("Type") ?? "").EndsWith("/image", StringComparison.Ordinal))
                    .ToDictionary(r => (string)r.Attribute("Id"), r => (string)r.Attribute("Target"));
                var media = new Dictionary<string, string>();
                var lines = new List<Line>();
                bool Visible(XElement node) => !node.Ancestors().Any(a => a.Name == w + "del" ||
                    a.Name == w + "moveFrom" || a.Name == w + "txbxContent" || a.Name.LocalName == "Fallback");
                void Inherit(string id, Dictionary<string, string> para, Dictionary<string, string> run, int depth = 0)
                {
                    if (id == null || !map.TryGetValue(id, out var style)) return;
                    if (depth > 24) throw new InvalidDataException();
                    Inherit(Value(style.Element(w + "basedOn")), para, run, depth + 1);
                    if (para != null) Properties(style.Element(w + "pPr"), para);
                    Properties(style.Element(w + "rPr"), run);
                }

                foreach (var p in doc.Descendants(w + "p").Where(Visible))
                {
                    token.ThrowIfCancellationRequested();
                    var pp = p.Element(w + "pPr");
                    string styleId = Value(pp?.Element(w + "pStyle")) ?? Value(normal, "styleId");
                    if (styleId?.Length > 128) throw new InvalidDataException();
                    var para = new Dictionary<string, string>();
                    var run = new Dictionary<string, string>();
                    Properties(defaults?.Element(w + "pPrDefault")?.Element(w + "pPr"), para);
                    Properties(defaults?.Element(w + "rPrDefault")?.Element(w + "rPr"), run);
                    Inherit(styleId, para, run);
                    if (styleId != null) para["段落样式"] = styleId;
                    Properties(pp, para);
                    Line Start()
                    {
                        var item = new Line();
                        foreach (var pair in para) item.Values.Add(pair.Key, pair.Value);
                        lines.Add(item);
                        return item;
                    }
                    var line = Start();
                    foreach (var r in p.Descendants(w + "r").Where(Visible))
                    {
                        token.ThrowIfCancellationRequested();
                        var rp = r.Element(w + "rPr");
                        var hidden = rp?.Element(w + "vanish");
                        if (hidden != null && !new[] { "0", "false", "off" }.Contains(Value(hidden))) continue;
                        var current = new Dictionary<string, string>(run);
                        Inherit(Value(rp?.Element(w + "rStyle")), null, current);
                        Properties(rp, current);
                        foreach (var child in r.Elements())
                        {
                            if (child.Name == w + "t") line.Run(child.Value.Length, current);
                            if (child.Name == w + "tab") line.Run(1, current);
                            if (child.Name == w + "br" || child.Name == w + "cr") line = Start();
                            if (child.Name != w + "drawing" && child.Name != w + "pict" && child.Name.LocalName != "AlternateContent") continue;
                            var size = child.Descendants().FirstOrDefault(e => e.Name.LocalName == "extent");
                            foreach (var image in child.Descendants().Where(e =>
                                (e.Name.LocalName == "blip" || e.Name.LocalName == "imagedata") && Visible(e)))
                            {
                                string id = image.Attributes().FirstOrDefault(a => a.Name.LocalName == "embed" || a.Name.LocalName == "id")?.Value;
                                if (id == null || !rels.TryGetValue(id, out var target) || target == null)
                                { line.Linked = true; continue; }
                                var uri = PackUriHelper.ResolvePartUri(new Uri("/word/document.xml", UriKind.Relative),
                                    new Uri(target, UriKind.Relative));
                                string file = uri.OriginalString.TrimStart('/');
                                if (!parts.TryGetValue(file, out var part) &&
                                    !parts.TryGetValue(Uri.UnescapeDataString(file), out part)) throw new InvalidDataException();
                                file = part.FullName;
                                if (!media.TryGetValue(file, out string hash))
                                {
                                    using (var stream = part.Open()) hash = TimedBackupPlan.Digest(stream);
                                    media.Add(file, hash);
                                }
                                string dimensions = size == null ? "无尺寸记录" :
                                    Measure((string)size.Attribute("cx"), 360000, "") + " × " +
                                    Measure((string)size.Attribute("cy"), 360000, " 厘米");
                                line.Images.Add(new Picture { Id = hash, Size = dimensions, Bytes = BackupEntry.FormatSize(part.Length),
                                    Type = Path.GetExtension(file).TrimStart('.').ToUpperInvariant() });
                            }
                        }
                    }
                }
                return lines;
            }
        }
    }
}

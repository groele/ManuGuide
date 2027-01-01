using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    public static partial class PackageReader
    {
        // Ruby text can contain a run inside an outer run. Preserve the outer state
        // while projecting the base characters without duplicating phonetic guides.
        private struct ParentRun
        {
            internal int Depth;
            internal bool Language, Visible;
        }

        private static bool Graphic(string name) =>
            name == "drawing" || name == "pict" || name == "txbxContent" || name == "object";

        private static bool HasLanguage(XmlReader reader, string ns) =>
            !string.IsNullOrWhiteSpace(reader.GetAttribute("val", ns)) ||
            !string.IsNullOrWhiteSpace(reader.GetAttribute("eastAsia", ns)) ||
            !string.IsNullOrWhiteSpace(reader.GetAttribute("bidi", ns));

        // One bounded pass. Count explicit XML signals only, never inherited styles, inferred
        // languages or an alternative branch the local reader cannot reliably select.
        private static string Story(XmlReader reader, CancellationToken token, bool version, HashSet<string> links,
            out DocumentEvidence evidence, HeaderFooterPrivacy.SectionLinks sections)
        {
            var text = new StringBuilder();
            // A field without a stored result must not silently erase a citation.
            // Track actual nonempty text runs, not structural tabs or paragraph breaks.
            var fields = new Stack<int>();
            var simpleFields = new Stack<KeyValuePair<int, int>>();
            int resultRuns = 0;
            int hidden = 0, skipDepth = -1, paragraph = -1, value = -1, body = -1;
            bool hasBody = false, hiddenRun = false;
            int run = -1, runProperties = -1, paragraphProperties = -1;
            Stack<ParentRun> parentRuns = null;
            int alternate = -1, pendingRevision = -1, tableDepth = 0;
            int paragraphs = 0, tables = 0, tableParagraphs = 0, captions = 0;
            int languageRuns = 0, hiddenRuns = 0, revisions = 0;
            bool caption = false, explicitLanguage = false, visibleRun = false, partial = false;
            string ns = null;
            while (reader.Read())
            {
                token.ThrowIfCancellationRequested();
                if (reader.Depth > 128 || text.Length > MaxText) throw new Rejected(TooLarge);
                if (version) VersionPackage.CheckLinks(reader, links);
                else sections?.Observe(reader);
                if (pendingRevision >= 0)
                {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == pendingRevision)
                        throw new Rejected(Revisions);
                    if (reader.NodeType == XmlNodeType.Element) pendingRevision = -1;
                }
                if (skipDepth >= 0)
                {
                    if (reader.Depth == skipDepth && reader.NodeType == XmlNodeType.EndElement) skipDepth = -1;
                    continue;
                }
                if (alternate >= 0)
                {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == alternate) alternate = -1;
                    else if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == ns)
                    {
                        // Graphics and text boxes are outside the main story in every branch.
                        // Never concatenate mutually exclusive Choice/Fallback text.
                        if (Graphic(reader.LocalName))
                        {
                            if (!reader.IsEmptyElement) skipDepth = reader.Depth;
                        }
                        else switch (reader.LocalName)
                        {
                            case "t": case "p": case "tbl": case "tab": case "br": case "cr":
                            case "noBreakHyphen": case "softHyphen": case "fldChar": case "altChunk":
                            case "subDoc": case "vanish": case "specVanish":
                                partial = true;
                                skipDepth = alternate;
                                alternate = -1;
                                break;
                        }
                    }
                    continue;
                }
                if (reader.NodeType == XmlNodeType.EndElement)
                {
                    if (simpleFields.Count != 0 && reader.Depth == simpleFields.Peek().Key)
                    {
                        int firstRun = simpleFields.Pop().Value;
                        if (resultRuns == firstRun) throw new Rejected(Fields);
                    }
                    if (reader.Depth == value) value = -1;
                    if (reader.Depth == runProperties) runProperties = -1;
                    if (reader.Depth == paragraphProperties) paragraphProperties = -1;
                    if (reader.Depth == run)
                    {
                        if (hiddenRun) hiddenRuns++;
                        else if (explicitLanguage && visibleRun) languageRuns++;
                        run = -1;
                        hiddenRun = explicitLanguage = visibleRun = false;
                        if (parentRuns != null && parentRuns.Count > 0)
                        {
                            var parent = parentRuns.Pop();
                            run = parent.Depth;
                            explicitLanguage = parent.Language;
                            visibleRun = parent.Visible;
                        }
                    }
                    if (reader.Depth == paragraph)
                    {
                        if (caption) captions++;
                        text.Append('\r');
                        paragraph = -1;
                        caption = false;
                    }
                    if (reader.LocalName == "tbl" && reader.NamespaceURI == ns && tableDepth > 0) tableDepth--;
                    if (reader.Depth == body) body = -1;
                    continue;
                }
                if (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.Whitespace ||
                    reader.NodeType == XmlNodeType.SignificantWhitespace || reader.NodeType == XmlNodeType.CDATA)
                {
                    if (value >= 0 && !hiddenRun && reader.Depth == value + 1 && !string.IsNullOrWhiteSpace(reader.Value))
                    {
                        resultRuns++;
                        if (hidden == 0 && run >= 0) visibleRun = true;
                    }
                    if (value >= 0 && hidden == 0 && !hiddenRun && reader.Depth == value + 1)
                    {
                        if (reader.Value.Length > MaxText - text.Length) throw new Rejected(TooLarge);
                        text.Append(reader.Value);
                    }
                    continue;
                }
                if (reader.NodeType != XmlNodeType.Element) continue;
                string name = reader.LocalName;
                if (reader.Depth == 0)
                {
                    ns = reader.NamespaceURI;
                    if (name != "document" || ns != W && ns != Strict) throw new Rejected(InvalidWord);
                    continue;
                }
                if (name == "AlternateContent" || Graphic(name))
                {
                    if (!reader.IsEmptyElement)
                    {
                        if (name == "AlternateContent" && !version && body >= 0) alternate = reader.Depth;
                        else skipDepth = reader.Depth;
                    }
                    continue;
                }
                if (reader.NamespaceURI != ns) continue;
                if (name == "body" && reader.Depth == 1)
                {
                    if (hasBody || reader.IsEmptyElement) throw new Rejected(InvalidWord);
                    body = reader.Depth;
                    hasBody = true;
                    continue;
                }
                if (body < 0) continue;
                switch (name)
                {
                    case "del": case "ins": case "moveFrom": case "moveTo":
                        // Final-view text is safe to project only for revision wrappers around
                        // paragraph content. Paragraph marks, table rows and empty markers
                        // require the host to resolve the actual paragraph boundaries.
                        if (!version)
                        {
                            if (reader.IsEmptyElement || paragraph < 0 || paragraphProperties >= 0 || run >= 0)
                                throw new Rejected(Revisions);
                            pendingRevision = reader.Depth;
                        }
                        revisions++;
                        if ((name == "del" || name == "moveFrom") && !reader.IsEmptyElement) skipDepth = reader.Depth;
                        break;
                    case "cellIns": case "cellDel": case "cellMerge":
                        if (!version) throw new Rejected(Revisions);
                        break;
                    case "rPrChange": case "pPrChange": case "sectPrChange": case "tblPrChange":
                    case "trPrChange": case "tcPrChange": case "tblGridChange": case "numberingChange":
                        // Old formatting can contain historical language, caption and vanish flags.
                        revisions++;
                        if (!reader.IsEmptyElement) skipDepth = reader.Depth;
                        break;
                    case "altChunk": case "subDoc":
                        throw new Rejected("主文档引用了未展开的内容，请核对合并后的文件。");
                    case "rt":
                        if (!reader.IsEmptyElement) skipDepth = reader.Depth;
                        break;
                    case "r":
                        if (reader.IsEmptyElement) break;
                        if (run >= 0)
                        {
                            if (hiddenRun) { skipDepth = reader.Depth; break; }
                            if (parentRuns == null) parentRuns = new Stack<ParentRun>();
                            parentRuns.Push(new ParentRun { Depth = run, Language = explicitLanguage, Visible = visibleRun });
                        }
                        run = reader.Depth;
                        explicitLanguage = visibleRun = false;
                        break;
                    case "rPr":
                        if (run >= 0 && reader.Depth == run + 1 && !reader.IsEmptyElement) runProperties = reader.Depth;
                        break;
                    case "vanish": case "specVanish":
                        if (run < 0) break;
                        string flag = reader.GetAttribute("val", ns);
                        if (flag != "0" && flag != "off" && flag != "false") hiddenRun = true;
                        break;
                    case "lang":
                        if (runProperties >= 0 && reader.Depth == runProperties + 1 && HasLanguage(reader, ns))
                            explicitLanguage = true;
                        break;
                    case "tbl":
                        tables++;
                        if (!reader.IsEmptyElement) tableDepth++;
                        break;
                    case "p":
                        if (paragraph >= 0) throw new Rejected(InvalidWord);
                        paragraphs++;
                        if (tableDepth != 0) tableParagraphs++;
                        if (!reader.IsEmptyElement) paragraph = reader.Depth;
                        else text.Append('\r');
                        break;
                    case "pPr":
                        if (paragraph >= 0 && reader.Depth == paragraph + 1 && !reader.IsEmptyElement)
                            paragraphProperties = reader.Depth;
                        break;
                    case "pStyle":
                        if (paragraphProperties >= 0 && reader.Depth == paragraphProperties + 1)
                        {
                            string style = reader.GetAttribute("val", ns);
                            if (string.Equals(style, "Caption", StringComparison.OrdinalIgnoreCase) || style == "题注")
                                caption = true;
                        }
                        break;
                    case "t":
                        if (paragraph >= 0 && !reader.IsEmptyElement) value = reader.Depth;
                        break;
                    case "fldSimple":
                        if (reader.IsEmptyElement) throw new Rejected(Fields);
                        simpleFields.Push(new KeyValuePair<int, int>(reader.Depth, resultRuns));
                        break;
                    case "instrText":
                        if (fields.Count == 0 || fields.Peek() >= 0) throw new Rejected(Fields);
                        break;
                    case "fldChar":
                        string kind = reader.GetAttribute("fldCharType", ns);
                        if (kind == "begin" && fields.Count < 64) { fields.Push(-1); hidden++; }
                        else if (kind == "separate" && fields.Count > 0 && fields.Peek() < 0)
                        { fields.Pop(); fields.Push(resultRuns); hidden--; }
                        else if (kind == "end" && fields.Count > 0)
                        {
                            int start = fields.Pop();
                            if (start < 0 || resultRuns == start) throw new Rejected(Fields);
                        }
                        else throw new Rejected(Fields);
                        break;
                    case "tab": case "br": case "cr": case "noBreakHyphen": case "softHyphen":
                        // A tab stop in pPr/tabs is layout metadata, not a character.
                        if (paragraph >= 0 && run >= 0 && reader.Depth == run + 1 && hidden == 0 && !hiddenRun)
                            text.Append(name == "tab" ? '\t' : name == "noBreakHyphen" ? '\u2011' :
                                name == "softHyphen" ? '\u00ad' : '\v');
                        break;
                }
            }
            if (!hasBody) throw new Rejected(InvalidWord);
            if (fields.Count != 0 || simpleFields.Count != 0) throw new Rejected(Fields);
            if (text.Length > MaxText) throw new Rejected(TooLarge);
            evidence = partial
                ? new DocumentEvidence("DOCX", null, null, null, null, null, null, null, true)
                : new DocumentEvidence("DOCX", paragraphs, tables, tableParagraphs, captions, languageRuns, hiddenRuns, revisions);
            return text.ToString();
        }
    }
}

using System;
using System.Collections.Generic;
using System.Threading;
using Heading = Manuscript_guide.Services.SubmissionLength.Heading;
using Label = Manuscript_guide.Services.SubmissionStructure.Part;

namespace Manuscript_guide.Services
{
    internal sealed partial class ManuscriptInsights
    {
        internal enum Part { Unassigned, Abstract, Keywords, Main, Methods, Legends, TableText, References, EndMatter, Supplement }
        internal struct Tally
        {
            internal int Words, Han;
            internal bool Empty => Words == 0 && Han == 0;
            public static Tally operator +(Tally a, Tally b) =>
                new Tally { Words = a.Words + b.Words, Han = a.Han + b.Han };
        }

        private readonly Tally[] totals = new Tally[Enum.GetValues(typeof(Part)).Length];
        internal Tally Total(Part part) => totals[(int)part];
        internal bool HasIntroduction, HasEnd, TableUncertain, Ambiguous;
        internal bool HasBody => !Total(Part.Main).Empty || !Total(Part.Methods).Empty;
        internal readonly Dictionary<SubmissionCheck, Part> ChapterParts = new Dictionary<SubmissionCheck, Part>();

        private static Part Classify(string text, int start, int end, out int content, out bool intro)
        {
            content = end;
            intro = false;
            string key = end - start <= 256 ? SubmissionSections.HeadingKey(text.Substring(start, end - start)) : "";
            switch (SubmissionLength.Recognize(key))
            {
                case Heading.Intro: intro = true; return Part.Main;
                case Heading.Body: return Part.Main;
                case Heading.Methods: return Part.Methods;
                case Heading.References: return Part.References;
                case Heading.Supplement: case Heading.Appendix: return Part.Supplement;
                case Heading.Captions: return Part.Legends;
                case Heading.Statements: case Heading.Thanks: return Part.EndMatter;
            }
            switch (key)
            {
                case "MAIN TEXT": case "MAIN": case "正文": intro = true; return Part.Main;
                case "BACKGROUND": case "背景": case "研究背景": case "THEORY": case "理论":
                case "RESULTS AND DISCUSSIONS": case "LIMITATIONS": case "研究局限":
                case "CONCLUSION AND OUTLOOK": case "结论与展望": return Part.Main;
                case "EXPERIMENTAL": case "EXPERIMENTAL DETAILS": case "MATERIALS AND METHODS (ONLINE)":
                case "COMPUTATIONAL METHODS": case "EXPERIMENTAL PROCEDURES": case "计算方法":
                case "实验": case "实验材料与方法": return Part.Methods;
                case "TABLES": case "FIGURES": case "FIGURES AND TABLES": return Part.Legends;
                case "ADDITIONAL INFORMATION": case "AUTHOR INFORMATION": case "ACKNOWLEDGEMENT":
                case "ACKNOWLEDGMENT": case "FUNDING INFORMATION": case "DECLARATION OF INTERESTS":
                case "CREDIT AUTHORSHIP CONTRIBUTION STATEMENT": return Part.EndMatter;
            }
            // Inline labels such as "Abstract: ..." keep the text after the label.
            switch (SubmissionStructure.Heading(text, start, end, true, out content))
            {
                case Label.English: case Label.Chinese: return Part.Abstract;
                case Label.Keywords: return Part.Keywords;
                case Label.Data: case Label.Interests: case Label.Authors: case Label.Funding: return Part.EndMatter;
                default: return Part.Unassigned;
            }
        }

        private void CountSections(string text, CancellationToken token, ISet<int> captions, IReadOnlyList<string> tables)
        {
            // Match visible table text in order. Word offsets include hidden field
            // codes and cannot index a visible WPF snapshot directly.
            int tableIndex = 0, tableStart = -1, tableEnd = 0;
            void NextTable()
            {
                tableStart = -1;
                if (tables == null || tableIndex >= tables.Count) return;
                string block = tables[tableIndex++];
                if (!string.IsNullOrEmpty(block) && block.IndexOf('\a') >= 0)
                    tableStart = text.IndexOf(block, tableEnd, StringComparison.Ordinal);
                if (tableStart >= 0) tableEnd = tableStart + block.Length;
                else { TableUncertain = true; tableIndex = tables.Count; }
            }
            NextTable();
            var part = Part.Unassigned;
            string title = null, target = null;
            Tally chapter = default;
            bool inSupplement = false, inReferences = false, inAbstract = false;
            bool? abstractBoundaryAhead = null;
            void Finish()
            {
                if (title == null) return;
                var row = new SubmissionCheck(SubmissionLevel.Info, title,
                    $"英文词 {chapter.Words:N0}　汉字 {chapter.Han:N0}", target);
                if (Sections.Count < RowLimit)
                {
                    ChapterCounts.Add(row, (chapter.Words, chapter.Han));
                    ChapterParts.Add(row, part);
                }
                Add(Sections, row);
            }
            for (int pos = 0; pos < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int start = pos, end = text.IndexOfAny(Breaks, pos);
                if (end < 0) end = text.Length;
                pos = end + 1;
                if (tableStart >= 0 && start >= tableEnd) NextTable();
                bool table = tableStart >= 0 && start >= tableStart && start < tableEnd;
                if (!table && end < text.Length && (text[end] == '\a' ||
                    (text[end] == '\r' && end + 1 < text.Length && text[end + 1] == '\a')))
                {
                    table = true;
                    TableUncertain = true;
                }
                while (start < end && char.IsWhiteSpace(text[start])) start++;
                while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
                if (end == start) continue;
                bool caption = captions.Contains(start);
                if (!table && !caption)
                {
                    if (end - start <= 256 && SubmissionSections.ContentsLine(text.Substring(start, end - start))) continue;
                    Part next = Classify(text, start, end, out int content, out bool intro);
                    // Standalone headings inside a structured abstract can repeat
                    // Methods/Results. Keywords may end the abstract even when
                    // the manuscript has no separate introduction heading.
                    if (inAbstract && !intro && (next == Part.Main || next == Part.Methods) && !HasIntroduction)
                    {
                        if (!abstractBoundaryAhead.HasValue) abstractBoundaryAhead = HasAbstractBoundaryAhead(text, pos, token);
                        if (abstractBoundaryAhead.Value) continue;
                        Ambiguous = true;
                    }
                    if (next != Part.Unassigned)
                    {
                        Finish();
                        if (next == Part.Supplement) inSupplement = true;
                        if (next == Part.References) inReferences = true;
                        if (inSupplement) next = Part.Supplement;
                        else if (inReferences && (next == Part.Main || next == Part.Methods || next == Part.Abstract))
                        {
                            next = Part.References;
                            Ambiguous = true;
                        }
                        if (next == Part.Main && intro)
                        {
                            if (HasIntroduction) Ambiguous = true;
                            HasIntroduction = true;
                        }
                        inAbstract = next == Part.Abstract;
                        if (inAbstract || next == Part.Keywords || next == Part.Main || next == Part.Methods)
                            abstractBoundaryAhead = null;
                        if (next == Part.Main || next == Part.Methods) HasEnd = false;
                        if (HasBody && (next == Part.References || next == Part.EndMatter ||
                            next == Part.Supplement || next == Part.Legends)) HasEnd = true;
                        part = next;
                        title = text.Substring(start, Math.Min(100, content - start)).Trim().TrimEnd(':', '：', '—', '–');
                        target = content < end ? null : title;
                        chapter = default;
                        start = content;
                    }
                }
                if (start >= end) continue;
                SubmissionLength.Count(text, start, end, token, out int words, out int han);
                var count = new Tally { Words = words, Han = han };
                var bucket = inSupplement ? Part.Supplement : table ? Part.TableText :
                    caption ? Part.Legends : part;
                totals[(int)bucket] += count;
                if (bucket == part) chapter += count;
            }
            Finish();
        }

        private static bool HasAbstractBoundaryAhead(string text, int pos, CancellationToken token)
        {
            // Bound lookahead so a distant Keywords line later in the paper cannot
            // swallow the main body (Methods/Results/Discussion) into an earlier abstract.
            const int MaxAbstractCharsAhead = 6000;
            const int MaxAbstractLinesAhead = 24;
            int limit = Math.Min(text.Length, pos + MaxAbstractCharsAhead);
            int seenLines = 0;
            for (int i = pos; i < limit && seenLines < MaxAbstractLinesAhead;)
            {
                token.ThrowIfCancellationRequested();
                int end = text.IndexOfAny(Breaks, i);
                if (end == -1) end = text.Length;
                int first = i;
                while (first < end && char.IsWhiteSpace(text[first])) first++;
                if (first < end)
                {
                    seenLines++;
                    if (SubmissionStructure.Heading(text, first, end, true, out _) == Label.Keywords)
                        return true;
                    if (end - first <= 100)
                    {
                        string key = SubmissionSections.HeadingKey(text.Substring(first, end - first));
                        if (SubmissionLength.Recognize(key) == Heading.Intro || key == "正文" || key == "MAIN TEXT" || key == "MAIN") return true;
                        if (SubmissionSections.IsEnd(key)) return false;
                    }
                }
                i = end + 1;
            }
            return false;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Both checks use the same boundaries and numbered, non-bibliography paragraphs.
    internal struct PackageParagraph
    {
        internal int Start, End, Number;
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\u2028', '\u2029' };
        private static readonly HashSet<string> References = new HashSet<string>(StringComparer.Ordinal)
        {
            "REFERENCES", "REFERENCE", "REFERENCE LIST", "BIBLIOGRAPHY", "WORKS CITED", "LITERATURE CITED",
            "REFERENCES CITED", "REFERENCES AND NOTES", "参考文献", "参考资料", "引用文献", "参考文献（REFERENCES）",
            "参考文献(REFERENCES)", "REFERENCES (参考文献)", "REFERENCES（参考文献）",
            "SUPPLEMENTARY REFERENCES", "SUPPLEMENTAL REFERENCES", "补充参考文献", "补充文献"
        };
        private static readonly HashSet<string> Legends = new HashSet<string>(StringComparer.Ordinal)
        {
            "FIGURE LEGENDS", "FIGURE CAPTIONS", "TABLE LEGENDS", "TABLE CAPTIONS", "FIGURES", "TABLES",
            "图注", "图表说明", "表注", "图题", "表题"
        };
        private static readonly Regex Caption = new Regex(
            @"\A\s*(?:(?:(?:supplementary|supplemental|supporting)\s+)?(?:fig(?:ure)?|table|tab)\.?|(?:补充|附|补)?[图表])\s*S?\s*[0-9]{1,4}\s*[.:：。|｜—–-]",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));

        internal static IEnumerable<PackageParagraph> Prose(string text, CancellationToken token)
        {
            bool bibliography = false;
            int line = 0;
            for (int pos = 0; pos < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int start = pos;
                int end = text.IndexOfAny(Breaks, pos);
                if (end < 0) end = text.Length;
                pos = end + 1;
                if (pos < text.Length && text[end] == '\r' && text[pos] == '\n') ++pos;
                ++line;
                int first = start;
                while (first < end && char.IsWhiteSpace(text[first])) ++first;
                if (first == end) continue;
                // Don't normalize every short prose line. Reference headings
                // start with a few initials, a number, a prefix or a bracket.
                char initial = char.ToUpperInvariant(text[first]);
                if (end - first <= 96 && (bibliography || initial >= 128 || char.IsDigit(initial) ||
                    "RBWLSCPIXV[(".IndexOf(initial) >= 0))
                {
                    string heading = SubmissionSections.HeadingKey(text.Substring(first, end - first));
                    // Only a single terminal stop may follow an otherwise exact heading.
                    // In particular, do not turn a dotted table of contents into a section.
                    if (heading.Length > 0 && ".。．".IndexOf(heading[heading.Length - 1]) >= 0)
                        heading = heading.Substring(0, heading.Length - 1).TrimEnd();
                    if (References.Contains(heading)) { bibliography = true; continue; }
                    if (bibliography && (Legends.Contains(heading) || SubmissionSections.IsEnd(heading)))
                    { bibliography = false; continue; }
                }
                if (bibliography)
                {
                    if (!Caption.IsMatch(text.Substring(first, Math.Min(end - first, 96)))) continue;
                    bibliography = false;
                }
                yield return new PackageParagraph { Start = start, End = end, Number = line };
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public partial class CapitalizationScanner
    {
        // The only possible delimiter is " (". Testing the long, greedy name
        // expression at every word boundary is expensive even on a page with
        // no definitions. Search for '(' first and run the identical regex in
        // the small window that can contain that definition.
        private static IEnumerable<Match> EnumerateDefinitions(string text)
        {
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start), end = Math.Min(text.Length, span.End);
                int previousOpen = start;
                for (int cursor = start; cursor < end;)
                {
                    int open = text.IndexOf('(', cursor, end - cursor);
                    if (open < 0) break;
                    DocumentScanContext.CheckCancellation();
                    cursor = open + 1;

                    // '(' cannot occur in the name. Include the previous delimiter or
                    // one character before the longest possible name so \b sees the
                    // same predecessor as in the original scannable span.
                    int left = Math.Max(previousOpen, open - (80 + 2));
                    previousOpen = open;
                    if (open - start < 4 || end - open < 4 || text[open - 1] != ' ' ||
                        text[open + 1] < 'A' || text[open + 1] > 'Z' ||
                        text[open + 2] < 'A' || text[open + 2] > 'Z') continue;

                    // '(' + at most six initials + ')' + one lookahead character.
                    int right = open + Math.Min(end - open, 6 + 3);
                    Match match = DefinitionRegex.Match(text, left, right - left);
                    if (match.Success && match.Groups[2].Index == open + 1) yield return match;
                }
            }
        }

        // These two diagnostics only accept whole ASCII words. Walk each readable
        // range directly, preserving the Unicode word boundaries of .NET regex \b.
        // A span edge acts as the edge of the regex input, even beside hidden text.
        private static IEnumerable<(int Index, int Length)> Words(string text, bool acronyms)
        {
            var token = DocumentScanContext.CurrentToken;
            int min = acronyms ? 2 : 3, max = acronyms ? 6 : 20;
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start), end = Math.Min(text.Length, span.End);
                for (int cursor = start; cursor < end;)
                {
                    if ((cursor & 1023) == 0) token.ThrowIfCancellationRequested();
                    int first = cursor;
                    if (!IsAsciiLetter(text[cursor++])) continue;
                    bool upper = text[first] <= 'Z';
                    while (cursor < end && IsAsciiLetter(text[cursor]))
                    {
                        if ((cursor & 1023) == 0) token.ThrowIfCancellationRequested();
                        if (text[cursor++] > 'Z') upper = false;
                    }
                    int length = cursor - first;
                    if (length < min || length > max || (acronyms && !upper) ||
                        (first > start && IsWordCharacter(text[first - 1])) ||
                        (cursor < end && IsWordCharacter(text[cursor]))) continue;
                    if (!acronyms)
                    {
                        // Match the original (^|\r|\n|[.!?]\s+) sentence prefix.
                        if (first == start || text[first - 1] == '\r' || text[first - 1] == '\n') continue;
                        int previous = first - 1;
                        while (previous >= start && char.IsWhiteSpace(text[previous]))
                        {
                            if ((previous & 1023) == 0) token.ThrowIfCancellationRequested();
                            previous--;
                        }
                        if (previous >= start && previous < first - 1 &&
                            (text[previous] == '.' || text[previous] == '!' || text[previous] == '?')) continue;
                    }
                    yield return (first, length);
                }
            }
        }

        private static bool IsWordCharacter(char c)
        {
            if (c < 128) return IsAsciiLetter(c) || (c >= '0' && c <= '9') || c == '_';
            if (char.IsLetterOrDigit(c) || c == '\u200C' || c == '\u200D') return true;
            var category = char.GetUnicodeCategory(c);
            return category == System.Globalization.UnicodeCategory.NonSpacingMark ||
                   category == System.Globalization.UnicodeCategory.ConnectorPunctuation;
        }

        private bool TryExtractAcronymDefinition(string rawFullName, string acronym, out int startOffset, out string trimmedFull)
        {
            startOffset = 0;
            trimmedFull = null;
            var tokens = new List<(int Start, int Length, string Word)>();
            for (int i = 0; i < rawFullName.Length;)
            {
                while (i < rawFullName.Length && !char.IsLetter(rawFullName[i])) i++;
                if (i >= rawFullName.Length) break;
                int first = i;
                while (i < rawFullName.Length && char.IsLetter(rawFullName[i])) i++;
                tokens.Add((first, i - first, rawFullName.Substring(first, i - first)));
            }

            // Read backwards from the parenthesis. An established abbreviation
            // can contribute several initials, e.g. time-resolved PL (TRPL).
            int acronymIndex = acronym.Length - 1;
            int firstMatchedToken = -1;
            for (int i = tokens.Count - 1; i >= 0 && acronymIndex >= 0; i--)
            {
                string word = tokens[i].Word;
                if (word.Length > 1 && word.Length <= acronymIndex + 1 &&
                    string.CompareOrdinal(acronym, acronymIndex + 1 - word.Length, word, 0, word.Length) == 0)
                {
                    acronymIndex -= word.Length;
                    firstMatchedToken = i;
                }
                else if (char.ToUpperInvariant(word[0]) == acronym[acronymIndex])
                {
                    acronymIndex--;
                    firstMatchedToken = i;
                }
                else if (acronymIndex >= 1 && acronym[acronymIndex - 1] == 'H' &&
                    acronym[acronymIndex] == 'B' &&
                    (word.StartsWith("homobilayer", StringComparison.OrdinalIgnoreCase) ||
                     word.StartsWith("heterobilayer", StringComparison.OrdinalIgnoreCase)))
                {
                    acronymIndex -= 2;
                    firstMatchedToken = i;
                }
            }

            if (acronymIndex >= 0 || firstMatchedToken < 0) return false;
            startOffset = tokens[firstMatchedToken].Start;
            trimmedFull = rawFullName.Substring(startOffset).Trim();
            return trimmedFull.Length > 0;
        }

        private bool IsRomanNumeral(string text)
        {
            return RomanNumeralRegex.IsMatch(text);
        }

        private bool LooksLikeMaterialOrUnitToken(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            if (UnitTokenRegex.IsMatch(text))
            {
                return true;
            }

            return MaterialTokenRegex.IsMatch(text);
        }
    }
}

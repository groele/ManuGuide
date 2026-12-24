using System;
using System.Collections.Generic;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public static class SubscriptFormatter
    {
        private const string UnicodeSubs = "₀₁₂₃₄₅₆₇₈₉ₓ";
        private const string UnicodeSups = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼";

        // The scanner has already produced the replacement text. Keep its original
        // marker positions: the plain text "SO42-" alone cannot identify the charge.
        internal static void ApplyIssue(Document doc, Range range, string original,
            string replacement, string subtype, bool native)
        {
            if (!string.Equals(range.Text, replacement, StringComparison.Ordinal))
                throw new InvalidOperationException("角标目标已变化。");
            int origin = range.Start;
            if (subtype == "UnicodeSubscript")
            {
                if (!native || ConvertToAsciiText(original, null) != replacement)
                    throw new InvalidOperationException("请按当前角标设置重新检测。");
                ApplyUnicodeRuns(doc, origin, original);
            }
            else if (subtype == "LaTeXStyleClean")
            {
                int mark = original.IndexOfAny(new[] { '_', '^' });
                if (mark <= 0 || mark >= replacement.Length ||
                    (original[mark + 1] == '{') != original.EndsWith("}", StringComparison.Ordinal) ||
                    original.Substring(0, mark) + original.Substring(mark + 1).Trim('{', '}') != replacement)
                    throw new InvalidOperationException("无法验证行内角标。");
                // The recommendation is plain text even in Unicode mode. Use
                // native formatting for suffixes without Unicode equivalents.
                Font font = doc.Range(origin + mark, origin + replacement.Length).Font;
                if (original[mark] == '^') font.Superscript = 1;
                else
                {
                    font.Subscript = 1;
                    font.Italic = 0;
                }
            }
            else if (subtype == "DescriptiveSubscript")
                ApplyCorrection(doc, range, replacement, "desc", true);
            else
            {
                string expected = native ? original : ConvertToUnicodeSubSup(original, "chemical");
                if (expected != replacement)
                    throw new InvalidOperationException("请按当前角标设置重新检测。");
                ApplyCorrection(doc, range, replacement, "chemical", native);
            }
        }

        private static int Marker(char c) =>
            UnicodeSubs.IndexOf(c) >= 0 ? -1 : UnicodeSups.IndexOf(c) >= 0 ? 1 : 0;

        // Shared by the WPF card and the offline report. Only change display
        // positions here. Clipboard text and the actual replacement stay ASCII.
        internal static IEnumerable<(string Text, int Position)> PreviewRuns(IssueItem issue)
        {
            string text = issue?.RecommendFix ?? string.Empty;
            string original = issue?.OriginalText ?? string.Empty;
            if (issue == null || issue.Type != "sub" || text.Length > 512 || original.Length > 512)
            {
                yield return (text, 0);
                yield break;
            }
            int mark = original.IndexOfAny(new[] { '_', '^' });
            int Position(int index)
            {
                switch (issue.Subtype)
                {
                    case "UnicodeSubscript":
                        return original.Length == text.Length && original != text ? Marker(original[index]) : 0;
                    case "ChemicalSubscriptMissing":
                        return text == original && char.IsDigit(text[index]) ? -1 : 0;
                    case "LaTeXStyleClean":
                        return mark > 0 && index >= mark ? (original[mark] == '^' ? 1 : -1) : 0;
                    case "DescriptiveSubscript":
                        return index > 0 ? -1 : 0;
                    default: return 0;
                }
            }
            for (int i = 0; i < text.Length;)
            {
                int start = i, position = Position(i++);
                while (i < text.Length && Position(i) == position) i++;
                yield return (text.Substring(start, i - start), position);
            }
        }

        private static void ApplyUnicodeRuns(Document doc, int origin, string source)
        {
            for (int i = 0; i < source.Length;)
            {
                int kind = Marker(source[i]);
                if (kind == 0) { i++; continue; }
                int start = i++;
                while (i < source.Length && Marker(source[i]) == kind) i++;
                Font font = doc.Range(origin + start, origin + i).Font;
                if (kind < 0) font.Subscript = 1;
                else font.Superscript = 1;
            }
        }

        public static void ApplyCorrection(Document doc, Range range, string rawText, string formatType, bool useNativeFormat)
        {
            if (string.IsNullOrEmpty(rawText)) return;
            int origin = range.Start;
            bool desc = formatType == "desc";
            string text = useNativeFormat || desc ? ConvertToAsciiText(rawText, formatType)
                : ConvertToUnicodeSubSup(rawText, formatType);
            if (!string.Equals(range.Text, text, StringComparison.Ordinal)) range.Text = text;
            if (desc)
            {
                if (text.Length < 2) return;
                Font suffix = doc.Range(origin + 1, origin + text.Length).Font;
                suffix.Subscript = 1;
                suffix.Italic = 0;
                return;
            }
            if (!useNativeFormat)
            {
                // Do not reset italics or positions on the base letters.
                for (int i = 0; i < text.Length;)
                {
                    if (Marker(text[i]) == 0) { i++; continue; }
                    int start = i++;
                    while (i < text.Length && Marker(text[i]) != 0) i++;
                    Font font = doc.Range(origin + start, origin + i).Font;
                    font.Subscript = 0;
                    font.Superscript = 0;
                }
                return;
            }
            if (text != rawText)
            {
                ApplyUnicodeRuns(doc, origin, rawText);
                return;
            }
            if (formatType == "unit")
            {
                int start = text.Length;
                while (start > 0 && char.IsDigit(text[start - 1])) start--;
                if (start > 0 && "-−+=".IndexOf(text[start - 1]) >= 0) start--;
                if (start < text.Length) doc.Range(origin + start, origin + text.Length).Font.Superscript = 1;
                return;
            }
            if (formatType != "chemical") return;
            for (int i = 0; i < text.Length;)
            {
                if (!char.IsDigit(text[i])) { i++; continue; }
                int start = i++;
                while (i < text.Length && char.IsDigit(text[i])) i++;
                doc.Range(origin + start, origin + i).Font.Subscript = 1;
            }
        }

        // Translates Unicode subscript/superscript back to standard ASCII
        public static string ConvertToAsciiText(string input, string formatType)
        {
            if (string.IsNullOrEmpty(input)) return input;

            // Subscript translations
            string asciiSubs   = "0123456789x";

            // Superscript translations
            string asciiSups   = "0123456789+-=";

            char[] chars = input.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                int subIdx = UnicodeSubs.IndexOf(chars[i]);
                if (subIdx >= 0)
                {
                    chars[i] = asciiSubs[subIdx];
                    continue;
                }

                int supIdx = UnicodeSups.IndexOf(chars[i]);
                if (supIdx >= 0)
                {
                    chars[i] = asciiSups[supIdx];
                }
            }

            string result = new string(chars);
            if (formatType == "desc" && result.Contains("_"))
            {
                // Remove LaTeX elements
                result = result.Replace("_", "").Replace("{", "").Replace("}", "");
            }
            return result;
        }

        // Converts ASCII to physical Unicode subscript/superscript (Fallback Mode)
        public static string ConvertToUnicodeSubSup(string input, string formatType)
        {
            if (string.IsNullOrEmpty(input)) return input;
            
            if (formatType == "chemical")
            {
                // Al2O3 -> Al₂O₃
                return input.Replace("0", "₀").Replace("1", "₁").Replace("2", "₂")
                            .Replace("3", "₃").Replace("4", "₄").Replace("5", "₅")
                            .Replace("6", "₆").Replace("7", "₇").Replace("8", "₈")
                            .Replace("9", "₉");
            }
            if (formatType == "unit")
            {
                return ConvertUnitExponentToUnicode(input);
            }
            return input;
        }

        private static string ConvertUnitExponentToUnicode(string input)
        {
            int exponentStart = input.LastIndexOf('^');
            string prefix;
            string exponent;
            if (exponentStart >= 0)
            {
                prefix = input.Substring(0, exponentStart);
                exponent = input.Substring(exponentStart + 1).Trim('{', '}');
            }
            else
            {
                int index = input.Length - 1;
                while (index >= 0 && char.IsDigit(input[index])) index--;
                if (index >= 0 && (input[index] == '-' || input[index] == '+' || input[index] == '=')) index--;
                exponentStart = index + 1;
                if (exponentStart >= input.Length)
                {
                    return input;
                }
                prefix = input.Substring(0, exponentStart);
                exponent = input.Substring(exponentStart);
            }

            const string ascii = "0123456789+-=";
            const string unicode = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼";
            char[] chars = exponent.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                int mapped = ascii.IndexOf(chars[i]);
                if (mapped < 0)
                {
                    return input;
                }
                chars[i] = unicode[mapped];
            }
            return prefix + new string(chars);
        }
    }
}

using System;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public static class SubscriptFormatter
    {
        // Applies formatting based on settings preference
        public static void ApplyCorrection(Document doc, Range range, string rawText, string formatType, bool useNativeFormat)
        {
            if (!useNativeFormat)
            {
                // Fallback Mode: Physical Unicode character rewrite (Al₂O₃, cm⁻³)
                string unicodeText = ConvertToUnicodeSubSup(rawText, formatType);
                if (!string.Equals(range.Text, unicodeText, StringComparison.Ordinal))
                {
                    range.Text = unicodeText;
                }
                range.Font.Subscript = 0;
                range.Font.Superscript = 0;
                range.Font.Italic = 0;
                return;
            }

            // Primary Native Mode: Keep standard ASCII and apply Font Subscript/Superscript
            string cleanAscii = ConvertToAsciiText(rawText, formatType);
            if (!string.Equals(range.Text, cleanAscii, StringComparison.Ordinal))
            {
                range.Text = cleanAscii;
            }

            // Define the range of the newly inserted text
            Range formattedRange = doc.Range(range.Start, range.Start + cleanAscii.Length);
            formattedRange.Font.Subscript = 0;
            formattedRange.Font.Superscript = 0;

            if (formatType == "chemical" || formatType == "unit")
            {
                // The corrected token is already in memory. Format consecutive
                // digits/signs together without touching Word's shared Find state.
                bool unit = formatType == "unit";
                int origin = formattedRange.Start;
                int run = -1;
                for (int i = 0; i <= cleanAscii.Length; i++)
                {
                    if (i < cleanAscii.Length && (char.IsDigit(cleanAscii[i]) ||
                        (unit && "-−+=".IndexOf(cleanAscii[i]) >= 0)))
                    {
                        if (run < 0) run = i;
                    }
                    else if (run >= 0)
                    {
                        Font font = doc.Range(origin + run, origin + i).Font;
                        if (unit) font.Superscript = 1;
                        else font.Subscript = 1;
                        run = -1;
                    }
                }
            }
            else if (formatType == "desc")
            {
                // Academic descriptions: e.g., Eg -> E_g, where g is standard subscript (upright)
                // Use absolute character offset (Start + 1) instead of the slow Characters[2] COM call
                if (cleanAscii.Length > 1)
                {
                    Range subRange = doc.Range(formattedRange.Start + 1, formattedRange.End);
                    subRange.Font.Subscript = 1;
                    subRange.Font.Superscript = 0;
                    subRange.Font.Italic = 0; // Upright subscripts for physical labels
                }
            }
        }

        // Translates Unicode subscript/superscript back to standard ASCII
        public static string ConvertToAsciiText(string input, string formatType)
        {
            if (string.IsNullOrEmpty(input)) return input;

            // Subscript translations
            string unicodeSubs = "₀₁₂₃₄₅₆₇₈₉ₓ";
            string asciiSubs   = "0123456789x";

            // Superscript translations
            string unicodeSups = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼";
            string asciiSups   = "0123456789+-=";

            char[] chars = input.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                int subIdx = unicodeSubs.IndexOf(chars[i]);
                if (subIdx >= 0)
                {
                    chars[i] = asciiSubs[subIdx];
                    continue;
                }

                int supIdx = unicodeSups.IndexOf(chars[i]);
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

using System;
using System.Collections.Generic;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public partial class SubscriptScanner
    {
        private static bool IsLikelyElementFormulaToken(string token)
        {
            if (string.IsNullOrEmpty(token) || NonChemicalAcronymExclusions.Contains(token) || !DigitCheckRegex.IsMatch(token))
            {
                return false;
            }

            int index = 0;
            int elementCount = 0;

            while (index < token.Length)
            {
                if (!char.IsUpper(token[index]))
                {
                    return false;
                }

                string symbol = null;
                if (index + 1 < token.Length && char.IsLower(token[index + 1]))
                {
                    string twoChar = token.Substring(index, 2);
                    if (ElementSymbols.Contains(twoChar))
                    {
                        symbol = twoChar;
                        index += 2;
                    }
                }

                if (symbol == null)
                {
                    string oneChar = token.Substring(index, 1);
                    if (!ElementSymbols.Contains(oneChar))
                    {
                        return false;
                    }

                    index += 1;
                }

                elementCount++;

                int digitCount = 0;
                while (index < token.Length && char.IsDigit(token[index]))
                {
                    digitCount++;
                    if (digitCount > 3)
                    {
                        return false;
                    }

                    index++;
                }
            }

            if (elementCount >= 2)
            {
                return true;
            }

            return CommonSingleElementFormulaTokens.Contains(token);
        }

        private static bool LooksLikeSupplementalReferenceToken(string text, int index, string token)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(token))
            {
                return false;
            }

            if (!SuppRefTokenRegex.IsMatch(token))
            {
                return false;
            }

            int start = Math.Max(0, index - 28);
            string before = text.Substring(start, index - start);
            return SuppRefPrefixRegex.IsMatch(before);
        }

        private static bool HasUnformattedFormulaDigit(DocumentSnapshot snapshot, int start, int length)
        {
            for (int i = 0; i < length; i++)
            {
                char c = snapshot.FullText[start + i];
                if (char.IsDigit(c))
                {
                    if (!snapshot.Subscripts.IsSpanFullyCovered(start + i, start + i + 1))
                    {
                        return true;
                    }
                }
            }
            return false;
        }

        private static bool LooksLikeDescriptiveSubscriptContext(string text, int index, string token)
        {
            if (string.IsNullOrEmpty(token))
            {
                return false;
            }

            // Exclude kilobyte data-size units such as "256 kB" or "10 kB".
            if (token == "kB")
            {
                int beforeStart = Math.Max(0, index - 16);
                if (KilobytePrefixRegex.IsMatch(text.Substring(beforeStart, index - beforeStart)))
                {
                    return false;
                }
                return true;
            }

            // These compact physical labels are unambiguous enough to audit on
            // their own. Requiring a nearby keyword caused legitimate E_g/E_F
            // notation to disappear in short captions and table cells.
            if (token == "Eg" || token == "EF")
            {
                return true;
            }

            return LooksLikePhysicalContext(text, index);
        }

        private static bool LooksLikeInlineSubSup(string expression, string text, int index)
        {
            if (string.IsNullOrEmpty(expression))
            {
                return false;
            }

            if (UrlOrPathContextRegex.IsMatch(GetWindow(text, index, 32)))
            {
                return false;
            }

            if (expression.Contains("_"))
            {
                if (InlineBracedSubRegex.IsMatch(expression))
                {
                    return true;
                }

                // Require single-letter base + short subscript for unbraced "_"
                // so snake_case code identifiers (batch_size, p_value, train_loss) are never corrupted.
                return InlinePlainSubRegex.IsMatch(expression);
            }

            if (expression.Contains("^"))
            {
                if (InlineUnitSupRegex.IsMatch(expression))
                {
                    return true;
                }

                return LooksLikePhysicalContext(text, index);
            }

            return false;
        }

        private static bool LooksLikePhysicalContext(string text, int index)
        {
            string window = GetWindow(text, index, 52);
            return PhysicalContextRegex.IsMatch(window);
        }

        private static string GetWindow(string text, int index, int radius)
        {
            int start = Math.Max(0, index - radius);
            int end = Math.Min(text.Length, index + radius + 1);
            return text.Substring(start, end - start);
        }

        private void AddIssue(Document doc, string text, string subtype, int start, int length, string originalText, string recommendFix, string description, List<IssueItem> issues)
        {
            IssueItem issue = IssueMatchFactory.Create(
                doc,
                text,
                ModuleType,
                subtype,
                start,
                length,
                originalText,
                recommendFix,
                description);
            if (issue != null)
            {
                issues.Add(issue);
            }
        }
    }
}

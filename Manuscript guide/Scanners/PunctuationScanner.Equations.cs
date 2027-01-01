using System;
using System.Collections.Generic;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public partial class PunctuationScanner
    {
        private static bool AsciiLetter(char value) => (uint)((value | 32) - 'a') < 26;

        private static bool IsAsciiAlphaNumeric(char value) => AsciiLetter(value) || (uint)(value - '0') <= 9;

        private static bool IsTerminalPunctuation(char value) => ",.;:?!，。；：？！".IndexOf(value) >= 0;

        private void CheckEquationSpan(
            Document doc,
            string text,
            List<IssueItem> issues,
            int start,
            int end,
            bool checkSpacing,
            bool checkTerminalPunctuation)
        {
            if (checkSpacing && start > 0 && start <= text.Length)
            {
                string preText = text.Substring(start - 1, 1);
                if (IsAsciiAlphaNumeric(preText[0]))
                {
                    IssueItem issue = IssueMatchFactory.Create(
                        doc,
                        text,
                        ModuleType,
                        "EquationSpacing",
                        start - 1,
                        1,
                        preText,
                        preText + " ",
                        "公式域与前文英文单词之间缺失空格，建议添加半角空格以满足国际主流期刊排版规范。");
                    if (issue != null) issues.Add(issue);
                }
            }

            if (end < 0 || end >= text.Length) return;
            string postText = text.Substring(end, 1);

            if (checkSpacing && IsAsciiAlphaNumeric(postText[0]))
            {
                IssueItem issue = IssueMatchFactory.Create(
                    doc,
                    text,
                    ModuleType,
                    "EquationSpacing",
                    end,
                    1,
                    postText,
                    " " + postText,
                    "公式域与后文英文单词之间缺失空格，建议添加半角空格以满足国际主流期刊排版规范。");
                if (issue != null) issues.Add(issue);
            }

            if (checkTerminalPunctuation && end > 0 && (postText == "\r" || postText == "\n"))
            {
                string lastChar = text.Substring(end - 1, 1);
                if (!IsTerminalPunctuation(lastChar[0]))
                {
                    IssueItem issue = IssueMatchFactory.Create(
                        doc,
                        text,
                        ModuleType,
                        "EquationPunctuation",
                        end - 1,
                        1,
                        lastChar,
                        lastChar + ".",
                        "行内或独立公式作为句子结尾，末尾遗漏了标点符号（如句点“.”或逗号“,”），请检查并规范。");
                    if (issue != null) issues.Add(issue);
                }
            }
        }

        private void ScanEquationSpacingAndPunctuation(Document doc, string text, List<IssueItem> issues)
        {
            bool checkEquationSpacing = SettingsManager.IsRuleEnabled(ModuleType, "equation_spacing");
            bool checkEquationTerminalPunctuation = SettingsManager.IsRuleEnabled(ModuleType, "equation_terminal_punctuation");
            if (ProtectedRangeService.IsFormulaProtectionEnabled())
            {
                checkEquationSpacing = false;
                checkEquationTerminalPunctuation = false;
            }
            if (!checkEquationSpacing && !checkEquationTerminalPunctuation) return;

            var context = DocumentScanContext.Current;
            if (context != null && context.Snapshot != null)
            {
                foreach (var range in context.Snapshot.OMaths.Ranges)
                {
                    CheckEquationSpan(doc, text, issues, range.Start, range.End,
                        checkEquationSpacing, checkEquationTerminalPunctuation);
                }
                return;
            }

            // Fallback (only used if running outside snapshot context)
            try
            {
                foreach (OMath omath in doc.OMaths)
                {
                    DocumentScanContext.CheckCancellation();
                    Range omathRange = omath.Range;
                    int start = DocumentScanContext.DocumentPositionToTextOffset(doc, omathRange.Start);
                    int end = DocumentScanContext.DocumentPositionToTextOffset(doc, omathRange.End);
                    CheckEquationSpan(doc, text, issues, start, end,
                        checkEquationSpacing, checkEquationTerminalPunctuation);
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception)
            {
            }
        }
    }
}

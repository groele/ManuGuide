using System;
using Manuscript_guide.Models;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    internal sealed class ItalicsCorrectionActionProvider : ICorrectionActionProvider
    {
        public bool CanHandle(IssueItem issue)
        {
            return issue != null && (issue.Type == "ital" ||
                (issue.Type == "custom" && issue.JournalItalic.HasValue));
        }

        public Action<Word.Range> CreateAction(IssueItem issue, Word.Document doc)
        {
            // CorrectionTracker passes the verified post-replacement range and
            // saves its original runs for undo, including style-only corrections.
            if (issue.Type == "custom")
            {
                int italic = issue.JournalItalic.Value ? 1 : 0;
                return range => range.Font.Italic = italic;
            }

            if (issue.Subtype == "LatinUpright" || issue.Subtype == "MathFunctionUpright")
            {
                return (newRange) => { newRange.Font.Italic = 0; };
            }

            if (issue.Subtype == "VariableItalic")
            {
                return (newRange) => { newRange.Font.Italic = 1; };
            }

            return null;
        }
    }
}

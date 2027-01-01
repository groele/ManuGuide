using System;
using Manuscript_guide.Models;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    internal sealed class SubscriptCorrectionActionProvider : ICorrectionActionProvider
    {
        public bool CanHandle(IssueItem issue)
        {
            return issue != null && issue.Type == "sub";
        }

        public Action<Word.Range> CreateAction(IssueItem issue, Word.Document doc)
        {
            bool native = SettingsManager.Current.UseNativeSubscript;
            string original = issue.OriginalText;
            string replacement = issue.RecommendFix;
            string subtype = issue.Subtype;
            if (subtype == "UnicodeSubscript" && !native && original == replacement) return null;
            return range => SubscriptFormatter.ApplyIssue(
                doc, range, original, replacement, subtype, native);
        }
    }
}

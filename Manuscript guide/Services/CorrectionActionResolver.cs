using System;
using System.Collections.Generic;
using Word = Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    public interface ICorrectionActionProvider
    {
        bool CanHandle(IssueItem issue);
        Action<Word.Range> CreateAction(IssueItem issue, Word.Document doc);
    }

    public static class CorrectionActionResolver
    {
        private static readonly List<ICorrectionActionProvider> Providers = new List<ICorrectionActionProvider>
        {
            new SubscriptCorrectionActionProvider(),
            new ItalicsCorrectionActionProvider()
        };

        public static void Register(ICorrectionActionProvider provider)
        {
            if (provider != null)
            {
                Providers.Add(provider);
            }
        }

        public static Action<Word.Range> Resolve(IssueItem issue, Word.Document doc)
        {
            if (issue == null)
            {
                return null;
            }

            foreach (ICorrectionActionProvider provider in Providers)
            {
                if (provider.CanHandle(issue))
                {
                    return provider.CreateAction(issue, doc);
                }
            }

            return null;
        }
    }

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

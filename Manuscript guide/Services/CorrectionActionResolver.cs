using System;
using System.Collections.Generic;
using Manuscript_guide.Models;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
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
}

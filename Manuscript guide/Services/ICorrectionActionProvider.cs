using System;
using Manuscript_guide.Models;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public interface ICorrectionActionProvider
    {
        bool CanHandle(IssueItem issue);
        Action<Word.Range> CreateAction(IssueItem issue, Word.Document doc);
    }
}

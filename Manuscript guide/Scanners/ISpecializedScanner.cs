using System.Collections.Generic;
using Manuscript_guide.Models;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public interface ISpecializedScanner
    {
        string ModuleType { get; }
        List<IssueItem> Scan(Document doc);
    }
}

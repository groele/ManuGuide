using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Manuscript_guide.Services
{
    internal sealed class SubmissionSection
    {
        internal string Name => Aliases[0];
        internal IReadOnlyList<string> Aliases { get; }
        internal SubmissionSection(List<string> names) { Aliases = names.AsReadOnly(); }
    }
}

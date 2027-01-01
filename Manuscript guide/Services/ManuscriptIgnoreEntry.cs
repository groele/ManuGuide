using System.Text;

namespace Manuscript_guide.Services
{
    public sealed class ManuscriptIgnoreEntry
    {
        public string RuleId { get; set; }
        public string OriginalText { get; set; }
        public string Subtype { get; set; }
        public string CreatedUtc { get; set; }
    }
}

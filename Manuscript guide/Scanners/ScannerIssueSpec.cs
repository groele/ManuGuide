
namespace Manuscript_guide.Scanners
{
    public sealed class ScannerIssueSpec
    {
        public string Subtype { get; set; }
        public int Start { get; set; }
        public int Length { get; set; }
        public string OriginalText { get; set; }
        public string RecommendFix { get; set; }
        public string Description { get; set; }
    }
}

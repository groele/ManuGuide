
namespace Manuscript_guide.Services
{
    public sealed class ScannerTestCase
    {
        public string ModuleType { get; set; }
        public string Text { get; set; }
        public string[] ExpectedMatches { get; set; }
        public string[] ExpectedNonMatches { get; set; }
    }
}

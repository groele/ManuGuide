using System.Text.RegularExpressions;

namespace Manuscript_guide.Scanners
{
    public sealed class ScannerMatch
    {
        public ScannerMatch(Match match)
        {
            Match = match;
            Index = match.Index;
            Length = match.Length;
            Value = match.Value;
        }

        public Match Match { get; private set; }
        public int Index { get; private set; }
        public int Length { get; private set; }
        public string Value { get; private set; }
    }
}

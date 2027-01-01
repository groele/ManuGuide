using System.Globalization;
using System.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    internal sealed class SelectionFormatPreview
    {
        public int Start { get; }
        public int End { get; }
        public int ParagraphCount { get; }
        public string Summary { get; }
        internal int AreaStart { get; }
        internal int AreaEnd { get; }
        private readonly Word.Document owner;
        private readonly string text;
        private readonly SelectionFormatOptions settings;

        internal SelectionFormatPreview(Word.Document doc, Word.Range selected, Word.Range area, SelectionFormatOptions options)
        {
            owner = doc;
            Start = selected.Start;
            End = selected.End;
            AreaStart = area.Start;
            AreaEnd = area.End;
            text = area.Text;
            settings = options.Copy();
            ParagraphCount = area.Paragraphs.Count;
            Summary = settings.Describe(ParagraphCount);
        }

        internal bool Matches(SelectionFormatPreview other) =>
            other != null && ReferenceEquals(owner, other.owner) && Start == other.Start && End == other.End &&
            AreaStart == other.AreaStart && AreaEnd == other.AreaEnd && text == other.text &&
            ParagraphCount == other.ParagraphCount && settings.Matches(other.settings);
    }
}


namespace Manuscript_guide.Services
{
    // Keep values only. Retaining live Word.Range or Font objects would retain
    // documents, and their positions change after the next edit.
    internal struct NativeRun
    {
        public int Start, Length, Sub, Super, Italic;
    }
}

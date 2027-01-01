using System;


namespace Manuscript_guide.Models
{
    [Flags]
    public enum SnapshotFeatures
    {
        None = 0,
        Text = 1 << 0,
        Paragraphs = 1 << 1,
        ProtectedRanges = 1 << 2,
        Italics = 1 << 3,
        Subscripts = 1 << 4,
        Superscripts = 1 << 5,
        OMaths = 1 << 6,
        StandardText = Text | Paragraphs | ProtectedRanges,
        All = StandardText | Italics | Subscripts | Superscripts | OMaths
    }
}

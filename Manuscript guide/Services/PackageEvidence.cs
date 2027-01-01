using System.Globalization;

namespace Manuscript_guide.Services
{
    /// <summary>Position is one-based in the original selection, including unreadable files.</summary>
    public sealed class PackageEvidence
    {
        internal PackageEvidence(int position, PackageRole role, DocumentEvidence evidence)
        {
            Position = position;
            Role = role;
            Evidence = evidence;
        }

        public int Position { get; }
        public PackageRole Role { get; }
        public DocumentEvidence Evidence { get; }
    }
}

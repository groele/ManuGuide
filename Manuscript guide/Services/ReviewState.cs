
namespace Manuscript_guide.Services
{
    internal sealed class ReviewState
    {
        public bool Busy { get; set; }
        public bool CanExport { get; set; }
        public bool CanFix { get; set; }
        public bool CanNavigate { get; set; }
        public bool CanRescan { get; set; }
        public bool HasResults { get; set; }
        public bool CanRestoreIgnored { get; set; }
        public bool AutoOnly { get; set; }
    }
}

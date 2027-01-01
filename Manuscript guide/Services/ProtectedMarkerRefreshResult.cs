using System.Text;

namespace Manuscript_guide.Services
{
    public sealed class ProtectedMarkerRefreshResult
    {
        public int RemovedCount { get; set; }
        public int AppliedCount { get; set; }
        public int FailedCount { get; set; }
        public int SuppressedCount { get; set; }
    }
}

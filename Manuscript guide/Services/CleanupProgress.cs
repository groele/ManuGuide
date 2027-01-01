using System.Text;

namespace Manuscript_guide.Services
{
    internal sealed class CleanupProgress
    {
        internal CleanupProgress(string stage, int processed, int total, int bookmarks,
            int preservedShading = 0, int retainedBookmarks = 0)
        {
            Stage = stage;
            Processed = processed;
            Total = total;
            RemovedBookmarks = bookmarks;
            PreservedShading = preservedShading;
            RetainedBookmarks = retainedBookmarks;
        }

        public string Stage { get; }
        public int Processed { get; }
        public int Total { get; }
        public int RemovedBookmarks { get; }
        public int PreservedShading { get; }
        public int RetainedBookmarks { get; }
    }
}

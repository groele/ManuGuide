using System.Text;

namespace Manuscript_guide.Services
{
    public sealed class PackageFinding
    {
        internal PackageFinding(string level, string title, string detail, string localHint = null)
        {
            Level = level;
            Title = title;
            Detail = detail;
            LocalHint = localHint;
        }

        // Only the local WPF view may show journal terms or recognized short forms.
        // Never include hints in the public API, clipboard text or shared HTML.
        internal string LocalHint { get; }
        public string Level { get; }
        public string Title { get; }
        public string Detail { get; }
        public string Label => Level == "Info" ? "说明" : Level == "Review" ? "待确认" : "未核验";
    }
}

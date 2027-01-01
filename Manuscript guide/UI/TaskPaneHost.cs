using System.Windows.Forms;
using System.Windows.Forms.Integration;

namespace Manuscript_guide.UI
{
    // A host owns one visual root. The Word window owns the shared review session.
    public sealed class TaskPaneHost : UserControl
    {
        private readonly ElementHost elementHost;

        internal double ContentWidth => elementHost.Child?.RenderSize.Width ?? 0;

        internal TaskPaneHost(System.Windows.FrameworkElement content)
        {
            elementHost = new ElementHost { Dock = DockStyle.Fill, Child = content };
            Controls.Add(elementHost);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && !elementHost.IsDisposed) elementHost.Child = null;
            base.Dispose(disposing);
        }
    }
}

using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;

namespace Manuscript_guide.UI
{
    internal static class OfficeDisplay
    {
        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern bool GetClientRect(IntPtr hwnd, out System.Drawing.Rectangle bounds);

        internal static int Dpi(IntPtr hwnd, int fallback)
        {
            int dpi;
            try { dpi = (int)GetDpiForWindow(hwnd); }
            catch (EntryPointNotFoundException) { dpi = 0; }
            return dpi > 0 ? dpi : Math.Max(96, fallback);
        }

        // GetClientRect always returns a (0, 0) origin, including at mixed DPI.
        internal static int ClientWidth(IntPtr hwnd) =>
            GetClientRect(hwnd, out var bounds) ? bounds.Width : 0;
    }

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

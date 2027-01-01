using System;
using System.Runtime.InteropServices;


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
}

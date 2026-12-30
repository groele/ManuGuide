using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Security;
using System.Text;

namespace Manuscript_guide.Services
{
    // Widths are Office points. Never persist the file path, window handle,
    // visibility or docking state alongside this machine-local preference.
    internal sealed class PaneWidthPreferences
    {
        internal const int Default = 376;
        private const int Minimum = 260, Maximum = 640;
        private static readonly string[] Modules =
            { "overview", "format", "language", "science", "statistics", "figures", "keyword", "repairs", "rules" };
        private readonly string file;
        private int lastFrame, lastWidth, lastDpi;
        private string lastDisplay;

        internal PaneWidthPreferences(string module, string directory = null)
        {
            if (Array.IndexOf(Modules, module) < 0) return;
            if (directory == null)
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (string.IsNullOrEmpty(local)) return;
                directory = Path.Combine(local, "ManuGuide", "Layout");
            }
            file = Path.Combine(directory, module + ".width");
        }

        private static bool Expected(Exception ex) =>
            ex is IOException || ex is UnauthorizedAccessException || ex is SecurityException;

        internal int? InitialWidth(int frameWidth)
        {
            // On a narrow frame let Word choose. A temporary clamp is never saved.
            if (frameWidth < Minimum * 2) return null;
            int width = Default;
            try
            {
                if (file != null && File.Exists(file))
                {
                    using (var stream = File.OpenRead(file))
                    {
                        if (stream.Length == 3)
                        {
                            int candidate = 0;
                            for (int i = 0; i < 3; i++)
                            {
                                int digit = stream.ReadByte() - '0';
                                if (digit < 0 || digit > 9) { candidate = 0; break; }
                                candidate = candidate * 10 + digit;
                            }
                            if (candidate >= Minimum && candidate <= Maximum) width = candidate;
                        }
                    }
                }
            }
            catch (Exception ex) when (Expected(ex)) { Debug.WriteLine(ex); }
            return Math.Min(width, frameWidth / 2);
        }

        internal void Reset()
        {
            lastFrame = lastWidth = lastDpi = 0;
            lastDisplay = null;
        }

        // A tracker belongs to one pane in one window. An unchanged older window
        // must not overwrite a later resize just because it was closed last.
        internal void Observe(int frameWidth, int width, int dpi = 96, string display = null)
        {
            // A monitor move or scale transition may change the native splitter
            // even when Word reports exactly the same frame width in points.
            // Very small or oversized samples can occur mid-dock. The first
            // usable width after such a sample is layout, not a user resize.
            if (dpi <= 0 || width < Minimum || width > Maximum || width > frameWidth / 2)
            {
                Reset();
                return;
            }
            bool changed = frameWidth == lastFrame && lastWidth != 0 && width != lastWidth &&
                dpi == lastDpi && display == lastDisplay;
            lastFrame = frameWidth;
            lastWidth = width;
            lastDpi = dpi;
            lastDisplay = display;
            if (!changed || file == null) return;
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(file));
                string temp = file + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    File.WriteAllText(temp, width.ToString(CultureInfo.InvariantCulture), Encoding.ASCII);
                    if (File.Exists(file)) File.Replace(temp, file, null);
                    else File.Move(temp, file);
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
            catch (Exception ex) when (Expected(ex)) { Debug.WriteLine(ex); }
        }
    }
}

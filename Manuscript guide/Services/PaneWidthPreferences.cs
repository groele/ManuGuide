using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;

namespace Manuscript_guide.Services
{
    // Store only WPF device-independent widths (96 per inch). The Word frame
    // is in points, while the native splitter can report physical pixels.
    internal sealed class PaneWidthPreferences
    {
        internal const int Default = 400;
        // Allow for the native borders around the 260 DIP minimum viewport.
        private const int Minimum = 280, Maximum = 640;
        private int? preferred;
        private static readonly string[] Modules =
            { "overview", "format", "language", "science", "statistics", "figures", "keyword", "repairs", "rules" };
        private readonly string file;
        private int lastFrame, lastWidth, lastUnits;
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
            // A raw .width has no associated monitor scale, so it cannot be
            // safely replayed as a logical size.
            file = Path.Combine(directory, module + ".dip");
        }

        private static bool Expected(Exception ex) =>
            ex is IOException || ex is UnauthorizedAccessException || ex is SecurityException;

        internal static int FrameDips(int wordPoints) => (int)(wordPoints * 96.0 / 72);

        // Once mounted, use the actual WPF client to distinguish pixel, logical
        // and point-based hosts. The outer splitter includes Word's side borders.
        internal static int WidthUnits(int dpi, int nativeWidth, double clientDips)
        {
            bool Fits(int units)
            {
                double border = nativeWidth * 96.0 / units - clientDips;
                return border >= -1 && border <= 32;
            }
            if (dpi <= 0) dpi = 96;
            if (clientDips > 0 && !Fits(dpi))
            {
                if (Fits(96)) return 96;
                if (Fits(72)) return 72;
            }
            return dpi;
        }

        internal int? InitialWidth(int frameDips, int units = 96)
        {
            if (units <= 0 || frameDips < Minimum * 2) return null;
            if (!preferred.HasValue) preferred = ReadWidth();
            double dips = Math.Min(preferred.Value, frameDips / 2);
            return (int)Math.Round(dips * units / 96);
        }

        internal bool Constrained(int frameDips) => frameDips / 2 < (preferred ?? Default);

        private int ReadWidth()
        {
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
            return width;
        }

        // Only clear this add-in's known, per-module preferences. A narrow
        // frame or a manual resize never implicitly resets another module.
        internal static bool RestoreDefaults(string directory = null)
        {
            bool complete = true;
            foreach (string module in Modules)
            {
                var preference = new PaneWidthPreferences(module, directory);
                if (preference.file == null) continue;
                try { File.Delete(preference.file); }
                catch (DirectoryNotFoundException) { }
                catch (Exception ex) when (Expected(ex)) { Debug.WriteLine(ex); complete = false; }
            }
            return complete;
        }

        internal void RestoreSessionDefault()
        {
            preferred = Default;
            Reset();
        }

        internal void Reset()
        {
            lastFrame = lastWidth = lastUnits = 0;
            lastDisplay = null;
        }

        internal bool NeedsLayout(int frameDips, int units, string display) =>
            lastFrame != frameDips || lastUnits != units || lastDisplay != display;

        // A tracker belongs to one pane in one window. An unchanged older window
        // must not overwrite a later resize just because it was closed last.
        internal void Observe(int frameDips, int nativeWidth, int units = 96, string display = null)
        {
            int width = units > 0 ? (int)Math.Round(nativeWidth * 96.0 / units) : 0;
            bool stable = !NeedsLayout(frameDips, units, display);
            lastFrame = frameDips;
            lastUnits = units;
            lastDisplay = display;
            // Keep the frame baseline even when the splitter passes through
            // an unusable size. The next drag must not snap back to the default.
            if (width < Minimum || width > Maximum || width > frameDips / 2 + 1)
            {
                lastWidth = 0;
                return;
            }
            bool changed = stable && lastWidth > 0 && width != lastWidth;
            lastWidth = width;
            if (!changed) return;
            preferred = width;
            if (file == null) return;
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

using System;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    internal static class WordAppearance
    {
        private const string Office = @"Software\Microsoft\Office\16.0\Common";
        private const string Windows = @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";

        private static int? ReadNumber(string path, string name)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(path, false))
                    return key?.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames) as int?;
            }
            catch (UnauthorizedAccessException) { }
            catch (System.Security.SecurityException) { }
            catch (System.IO.IOException) { }
            catch (InvalidOperationException) { }
            return null;
        }

        internal static WordTheme Resolve(int? office, int? appsUseLightTheme)
        {
            switch (office)
            {
                case 3: return WordTheme.DarkGray;
                case 4: return WordTheme.Black;
                case 5: return WordTheme.White;
                case 7: return WordTheme.Colorful;
                // 6 means "Use system setting". Missing or unfamiliar values
                // use the same fallback instead of probing document content.
                default: return appsUseLightTheme == 0 ? WordTheme.Black : WordTheme.White;
            }
        }

        internal static WordTheme Read()
        {
            int? office = ReadNumber(Office, "UI Theme");
            bool useWindows = office != 3 && office != 4 && office != 5 && office != 7;
            return Resolve(office, useWindows ? ReadNumber(Windows, "AppsUseLightTheme") : null);
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows.Media;

namespace Manuscript_guide.Services
{
    // Keep the dropdowns and Word's localized font names on the same installed set.
    internal sealed class LocalFontFamilies
    {
        private static readonly Lazy<LocalFontFamilies> installed = new Lazy<LocalFontFamilies>(() => new LocalFontFamilies());
        internal static LocalFontFamilies Current => installed.Value;
        private readonly Dictionary<string, string> aliases = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        internal IReadOnlyList<string> Names { get; }

        private LocalFontFamilies()
        {
            var chinese = System.Windows.Markup.XmlLanguage.GetLanguage("zh-CN");
            var english = System.Windows.Markup.XmlLanguage.GetLanguage("en-US");
            foreach (var family in Fonts.SystemFontFamilies)
            {
                // WPF also supplies virtual fallback families such as Global Sans Serif.
                if (family.FamilyMaps.Count != 0) continue;
                var names = family.FamilyNames;
                if (!names.TryGetValue(chinese, out string display) && !names.TryGetValue(english, out display))
                    display = names.Values.FirstOrDefault();
                if (string.IsNullOrWhiteSpace(display) || display.StartsWith("@", StringComparison.Ordinal)) continue;
                foreach (var name in names.Values)
                    if (!string.IsNullOrWhiteSpace(name)) aliases[name] = display;
            }
            Names = aliases.Values.Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(name => name, StringComparer.CurrentCultureIgnoreCase).ToList().AsReadOnly();
        }

        internal string Resolve(string name) =>
            name != null && aliases.TryGetValue(name, out string display) ? display : null;
    }
}

using System;
using System.Globalization;

namespace Manuscript_guide.Services
{
    internal sealed partial class SelectionFormatOptions
    {
        partial void ValidateInstalledFonts()
        {
            foreach (string family in new[] { LatinFont, EastAsianFont })
                if (family != null && LocalFontFamilies.Current.Resolve(family) == null)
                    throw new InvalidOperationException("请使用本机已安装的字体。");
        }
    }
}

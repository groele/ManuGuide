using System;
using System.Linq;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunDefinitionScanTests()
        {
            Run("Abbreviation candidate windows preserve word boundaries and protected spans", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    const string first = "alpha beta (AB)";
                    string longest = new string('a', 75) + " beta (AB)";
                    string six = "alpha bravo charlie delta echo foxtrot (ABCDEF)";
                    string text = first + "\r" + longest + "\rX" + longest + "\r" +
                        six + "\r" + six + "x\r" + six + "\r" + first + "z";
                    var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                    using (DocumentScanContext.Begin(null, snapshot))
                    {
                        var duplicates = new CapitalizationScanner().Scan(null)
                            .Where(i => i.Subtype == "RedundantDefinition").ToArray();
                        AssertTrue(duplicates.Length == 2 && duplicates[0].Start == first.Length + 1 &&
                            duplicates[0].OriginalText == longest && duplicates[1].OriginalText == six &&
                            duplicates[1].Start == text.LastIndexOf(six, StringComparison.Ordinal),
                            "an 80-character name, Unicode word boundary or trailing lookahead changed");
                    }

                    // The two adjacent letters are hidden. A short regex window must
                    // neither borrow a letter from them nor look through the hidden span.
                    string prefix = first + "\rHIDDENx";
                    string masked = prefix + first + "zIGNORED\r" + first;
                    var clipped = CreateSnapshot(masked, new SnapshotTextSpan { End = first.Length },
                        new SnapshotTextSpan { Start = prefix.Length, End = prefix.Length + first.Length },
                        new SnapshotTextSpan { Start = masked.Length - first.Length, End = masked.Length - 3 },
                        new SnapshotTextSpan { Start = masked.Length - 2, End = masked.Length });
                    using (DocumentScanContext.Begin(null, clipped))
                    {
                        var duplicate = new CapitalizationScanner().Scan(null)
                            .Single(i => i.Subtype == "RedundantDefinition");
                        AssertTrue(duplicate.Start == prefix.Length && duplicate.OriginalText == first,
                            "a definition crossed a protected span or ignored a valid span boundary");
                    }
                }
            });
        }
    }
}

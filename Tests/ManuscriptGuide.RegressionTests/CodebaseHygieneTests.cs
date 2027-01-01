using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static readonly Regex HygieneUsingLineRegex = new Regex(
            @"^using\s+(?:(static)\s+)?(?:([A-Za-z_][A-Za-z0-9_]*)\s*=\s*)?([A-Za-z0-9_.]+)\s*;$",
            RegexOptions.Compiled);

        private static (int Group, string Primary, string Secondary) UsingSortKey(
            bool isStatic, string alias, string target)
        {
            if (!string.IsNullOrEmpty(alias)) return (3, alias, target);
            if (isStatic) return (2, target, string.Empty);
            if (string.Equals(target, "System", StringComparison.Ordinal)) return (0, string.Empty, string.Empty);
            if (target.StartsWith("System.", StringComparison.Ordinal)) return (0, target, string.Empty);
            return (1, target, string.Empty);
        }

        private static int CompareUsingKeys(
            (int Group, string Primary, string Secondary) a,
            (int Group, string Primary, string Secondary) b)
        {
            int c = a.Group.CompareTo(b.Group);
            if (c != 0) return c;
            c = string.CompareOrdinal(a.Primary, b.Primary);
            return c != 0 ? c : string.CompareOrdinal(a.Secondary, b.Secondary);
        }

        private static void RunCodebaseHygieneTests(string root, string[] csprojs)
        {
            Run("No duplicate project entries and all UI XAML files are registered as Page items", () =>
            {
                var errors = new List<string>();
                XNamespace ns = "http://schemas.microsoft.com/developer/msbuild/2003";
                foreach (string csproj in csprojs)
                {
                    string dir = Path.GetDirectoryName(csproj);
                    var doc = XDocument.Load(csproj);
                    foreach (string tag in new[] { "Compile", "Page" })
                    {
                        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var el in doc.Descendants(ns + tag))
                        {
                            string inc = (string)el.Attribute("Include");
                            if (string.IsNullOrWhiteSpace(inc)) continue;
                            if (!seen.Add(inc))
                                errors.Add($"Duplicate <{tag}> in {Path.GetFileName(csproj)}: {inc}");
                            if (tag == "Page" && !File.Exists(Path.GetFullPath(Path.Combine(dir, inc))))
                                errors.Add($"Missing <Page> file in {Path.GetFileName(csproj)}: {inc}");
                        }
                    }
                }

                string addInCsproj = Path.Combine(root, "Manuscript guide", "Manuscript guide.csproj");
                string uiDir = Path.Combine(root, "Manuscript guide", "UI");
                var pages = new HashSet<string>(
                    XDocument.Load(addInCsproj).Descendants(ns + "Page")
                        .Select(el => (string)el.Attribute("Include"))
                        .Where(inc => !string.IsNullOrWhiteSpace(inc))
                        .Select(inc => Path.GetFullPath(Path.Combine(root, "Manuscript guide", inc))),
                    StringComparer.OrdinalIgnoreCase);
                foreach (string xaml in Directory.EnumerateFiles(uiDir, "*.xaml", SearchOption.TopDirectoryOnly))
                {
                    if (!pages.Contains(Path.GetFullPath(xaml)))
                        errors.Add($"Orphan XAML not registered as <Page>: {xaml.Substring(root.Length + 1)}");
                }
                AssertTrue(errors.Count == 0, string.Join(" | ", errors.Take(8)));
            });

            Run("All non-designer C# files use UTF-8 without BOM, CRLF endings, trailing newline and no trailing whitespace", () =>
            {
                var errors = new List<string>();
                foreach (string csproj in csprojs)
                {
                    foreach (string file in ProjectCsFiles(Path.GetDirectoryName(csproj)))
                    {
                        string name = Path.GetFileName(file);
                        if (name.EndsWith(".Designer.cs", StringComparison.OrdinalIgnoreCase)) continue;
                        string rel = file.Substring(root.Length + 1);
                        byte[] bytes = File.ReadAllBytes(file);
                        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                            errors.Add($"BOM present: {rel}");
                        string text = Encoding.UTF8.GetString(bytes);
                        if (!text.EndsWith("\r\n", StringComparison.Ordinal))
                            errors.Add($"Missing CRLF EOF: {rel}");
                        string withoutCrlf = text.Replace("\r\n", string.Empty);
                        if (withoutCrlf.IndexOf('\n') >= 0 || withoutCrlf.IndexOf('\r') >= 0)
                            errors.Add($"Non-CRLF newline: {rel}");
                        foreach (string line in text.Replace("\r\n", "\n").Split('\n'))
                        {
                            if (line.EndsWith(" ", StringComparison.Ordinal) || line.EndsWith("\t", StringComparison.Ordinal))
                            {
                                errors.Add($"Trailing whitespace: {rel}");
                                break;
                            }
                        }
                    }
                }
                AssertTrue(errors.Count == 0, string.Join(" | ", errors.Take(8)));
            });

            Run("All non-designer C# files have deduplicated and canonically ordered using directives", () =>
            {
                var errors = new List<string>();
                foreach (string csproj in csprojs)
                {
                    foreach (string file in ProjectCsFiles(Path.GetDirectoryName(csproj)))
                    {
                        string name = Path.GetFileName(file);
                        if (name.EndsWith(".Designer.cs", StringComparison.OrdinalIgnoreCase)) continue;
                        string rel = file.Substring(root.Length + 1);
                        string[] lines = File.ReadAllText(file).Replace("\r\n", "\n").Split('\n');
                        var seen = new HashSet<string>(StringComparer.Ordinal);
                        (int Group, string Primary, string Secondary)? prev = null;
                        bool started = false;
                        foreach (string rawLine in lines)
                        {
                            string line = rawLine.Trim();
                            var match = HygieneUsingLineRegex.Match(line);
                            if (match.Success)
                            {
                                started = true;
                                if (!seen.Add(match.Value))
                                    errors.Add($"Duplicate using in {rel}: {match.Value}");
                                var key = UsingSortKey(
                                    match.Groups[1].Success,
                                    match.Groups[2].Value,
                                    match.Groups[3].Value);
                                if (prev.HasValue && CompareUsingKeys(prev.Value, key) > 0)
                                    errors.Add($"Out-of-order using in {rel}: {match.Value}");
                                prev = key;
                            }
                            else if (started && line.Length > 0 && !line.StartsWith("//", StringComparison.Ordinal))
                            {
                                break;
                            }
                        }
                    }
                }
                AssertTrue(errors.Count == 0, string.Join(" | ", errors.Take(8)));
            });
        }
    }
}

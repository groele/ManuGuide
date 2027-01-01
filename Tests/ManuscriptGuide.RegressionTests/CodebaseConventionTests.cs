using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private const int MaxSourceFileLines = 400;

        private static readonly Regex CSharpTokenRegex = new Regex(
            @"//[^\n]*|/\*[\s\S]*?\*/|@""(?:""""|[^""])*""|""(?:\\.|[^""\\])*""|'(?:\\.|[^'\\])*'|" +
            @"^\s*#[^\n]*|[{}()\[\];:,=]|" +
            @"\b(?:namespace|public|internal|private|protected|static|sealed|abstract|partial|readonly|unsafe|volatile|class|struct|interface|enum|delegate)\b|" +
            @"[A-Za-z_][A-Za-z0-9_]*",
            RegexOptions.Multiline | RegexOptions.Compiled);

        private static string FindRepositoryRoot()
        {
            var dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (dir != null)
            {
                if (File.Exists(Path.Combine(dir.FullName, "Core", "ManuGuide.Core.csproj")) &&
                    File.Exists(Path.Combine(dir.FullName, "Manuscript guide", "Manuscript guide.csproj")))
                {
                    return dir.FullName;
                }
                dir = dir.Parent;
            }
            throw new DirectoryNotFoundException("Could not locate ManuGuide repository root from test directory.");
        }

        private static int CountFileLines(string path)
        {
            string content = File.ReadAllText(path).Replace("\r\n", "\n").Replace("\r", "\n");
            if (content.EndsWith("\n", StringComparison.Ordinal))
                content = content.Substring(0, content.Length - 1);
            return content.Length == 0 ? 0 : content.Count(c => c == '\n') + 1;
        }

        private static List<(string Namespace, string Name, bool IsPartial)> ParseTopLevelTypes(string text)
        {
            var tokens = new List<string>();
            foreach (Match m in CSharpTokenRegex.Matches(text))
            {
                string s = m.Value;
                if (s.StartsWith("//", StringComparison.Ordinal) ||
                    s.StartsWith("/*", StringComparison.Ordinal) ||
                    s.StartsWith("\"", StringComparison.Ordinal) ||
                    s.StartsWith("@\"", StringComparison.Ordinal) ||
                    s.StartsWith("'", StringComparison.Ordinal) ||
                    s.TrimStart().StartsWith("#", StringComparison.Ordinal))
                    continue;
                tokens.Add(s);
            }

            var results = new List<(string, string, bool)>();
            int depth = 0;
            int? nsDepth = null;
            string nsName = null;
            for (int i = 0; i < tokens.Count; i++)
            {
                string t = tokens[i];
                if (t == "{") depth++;
                else if (t == "}")
                {
                    if (nsDepth.HasValue && depth == nsDepth.Value)
                    {
                        nsDepth = null;
                        nsName = null;
                    }
                    depth = Math.Max(0, depth - 1);
                }
                else if (t == "namespace" && depth == 0)
                {
                    int j = i + 1;
                    var parts = new List<string>();
                    while (j < tokens.Count && tokens[j] != "{")
                    {
                        if (tokens[j] != ".") parts.Add(tokens[j]);
                        j++;
                    }
                    nsName = string.Join(".", parts);
                    nsDepth = depth + 1;
                    depth++;
                    i = j;
                }
                else if (nsDepth.HasValue && depth == nsDepth.Value &&
                    (t == "class" || t == "struct" || t == "interface" || t == "enum" || t == "delegate"))
                {
                    string prev = i > 0 ? tokens[i - 1] : "";
                    if (prev == ":" || prev == ",") continue;
                    bool isPartial = prev == "partial" || (i > 1 && tokens[i - 2] == "partial");
                    string name;
                    if (t == "delegate")
                    {
                        int j = i + 1;
                        while (j < tokens.Count && tokens[j] != "(") j++;
                        name = j > 0 ? tokens[j - 1] : "";
                    }
                    else
                    {
                        name = i + 1 < tokens.Count ? tokens[i + 1] : "";
                    }
                    results.Add((nsName, name, isPartial));
                }
            }
            return results;
        }

        private static IEnumerable<string> ProjectCsFiles(string projectDir)
        {
            foreach (string file in Directory.EnumerateFiles(projectDir, "*.cs", SearchOption.AllDirectories))
            {
                string rel = file.Substring(projectDir.Length + 1);
                if (rel.StartsWith("bin\\", StringComparison.OrdinalIgnoreCase) ||
                    rel.StartsWith("obj\\", StringComparison.OrdinalIgnoreCase) ||
                    rel.StartsWith("dist\\", StringComparison.OrdinalIgnoreCase) ||
                    rel.IndexOf("\\bin\\", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    rel.IndexOf("\\obj\\", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    rel.IndexOf("\\dist\\", StringComparison.OrdinalIgnoreCase) >= 0)
                    continue;
                yield return Path.GetFullPath(file);
            }
        }

        private static List<string> CsprojCompilePaths(string csprojPath)
        {
            string projectDir = Path.GetDirectoryName(csprojPath);
            var doc = XDocument.Load(csprojPath);
            XNamespace ns = "http://schemas.microsoft.com/developer/msbuild/2003";
            return doc.Descendants(ns + "Compile")
                .Select(el => (string)el.Attribute("Include"))
                .Where(inc => !string.IsNullOrWhiteSpace(inc))
                .Select(inc => Path.GetFullPath(Path.Combine(projectDir, inc)))
                .ToList();
        }

        private static bool IsExpectedFileName(string fileName, string typeName, bool isPartial)
        {
            if (string.Equals(fileName, typeName + ".cs", StringComparison.Ordinal)) return true;
            if (string.Equals(fileName, typeName + ".xaml.cs", StringComparison.Ordinal)) return true;
            if (fileName.StartsWith(typeName + ".", StringComparison.Ordinal) &&
                fileName.EndsWith(".cs", StringComparison.Ordinal))
            {
                string feature = fileName.Substring(typeName.Length + 1, fileName.Length - typeName.Length - 4);
                return isPartial && feature.Length > 0 && char.IsUpper(feature[0]) && feature.IndexOf('.') < 0;
            }
            return false;
        }

        private static string ExpectedNamespace(string root, string fullPath)
        {
            string rel = fullPath.Substring(root.Length + 1);
            if (rel.StartsWith("Core\\", StringComparison.OrdinalIgnoreCase) ||
                rel.StartsWith("Tools\\ManuGuide.Cli\\", StringComparison.OrdinalIgnoreCase))
                return "ManuGuide";
            if (rel.StartsWith("Manuscript guide\\Models\\", StringComparison.OrdinalIgnoreCase))
                return "Manuscript_guide.Models";
            if (rel.StartsWith("Manuscript guide\\Scanners\\", StringComparison.OrdinalIgnoreCase))
                return "Manuscript_guide.Scanners";
            if (rel.StartsWith("Manuscript guide\\Services\\", StringComparison.OrdinalIgnoreCase))
                return "Manuscript_guide.Services";
            if (rel.StartsWith("Manuscript guide\\UI\\", StringComparison.OrdinalIgnoreCase))
                return "Manuscript_guide.UI";
            if (rel.StartsWith("Manuscript guide\\", StringComparison.OrdinalIgnoreCase))
                return "Manuscript_guide";
            return null;
        }

        private static void RunCodebaseConventionTests()
        {
            string root = FindRepositoryRoot();
            string[] csprojs =
            {
                Path.Combine(root, "Core", "ManuGuide.Core.csproj"),
                Path.Combine(root, "Tools", "ManuGuide.Cli", "ManuGuide.Cli.csproj"),
                Path.Combine(root, "Manuscript guide", "Manuscript guide.csproj"),
                Path.Combine(root, "Tests", "ManuscriptGuide.RegressionTests", "ManuscriptGuide.RegressionTests.csproj"),
            };
            string[] prodDirs =
            {
                Path.Combine(root, "Core"),
                Path.Combine(root, "Tools", "ManuGuide.Cli"),
                Path.Combine(root, "Manuscript guide"),
            };

            Run("All four csproj files stay synchronized with C# files on disk", () =>
            {
                var errors = new List<string>();
                foreach (string csproj in csprojs)
                {
                    string dir = Path.GetDirectoryName(csproj);
                    var declared = new HashSet<string>(CsprojCompilePaths(csproj), StringComparer.OrdinalIgnoreCase);
                    foreach (string inc in declared)
                        if (!File.Exists(inc))
                            errors.Add($"Missing file referenced in {Path.GetFileName(csproj)}: {inc}");
                    foreach (string diskFile in ProjectCsFiles(dir))
                        if (!declared.Contains(diskFile))
                            errors.Add($"Orphan file not in {Path.GetFileName(csproj)}: {diskFile}");
                }
                AssertTrue(errors.Count == 0, string.Join(" | ", errors.Take(8)));
            });

            Run("Every production C# file declares exactly one top-level type with standard naming and namespace", () =>
            {
                var errors = new List<string>();
                foreach (string dir in prodDirs)
                {
                    foreach (string file in ProjectCsFiles(dir))
                    {
                        string name = Path.GetFileName(file);
                        if (name.EndsWith(".Designer.cs", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(name, "AssemblyInfo.cs", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        string text = File.ReadAllText(file);
                        var types = ParseTopLevelTypes(text);
                        string rel = file.Substring(root.Length + 1);
                        if (types.Count != 1)
                        {
                            errors.Add($"{rel} declares {types.Count} top-level types");
                            continue;
                        }
                        var (ns, typeName, isPartial) = types[0];
                        string expectedNs = ExpectedNamespace(root, file);
                        if (expectedNs != null && !string.Equals(ns, expectedNs, StringComparison.Ordinal))
                            errors.Add($"{rel} namespace '{ns}' != '{expectedNs}'");
                        if (!IsExpectedFileName(name, typeName, isPartial))
                            errors.Add($"{rel} does not match type '{typeName}' (partial={isPartial})");
                    }
                }
                AssertTrue(errors.Count == 0, string.Join(" | ", errors.Take(8)));
            });

            Run("Every C# source and test file stays within the 400-line maintainability budget", () =>
            {
                var violations = new List<string>();
                foreach (string csproj in csprojs)
                {
                    foreach (string file in ProjectCsFiles(Path.GetDirectoryName(csproj)))
                    {
                        string name = Path.GetFileName(file);
                        if (name.EndsWith(".Designer.cs", StringComparison.OrdinalIgnoreCase)) continue;
                        int lines = CountFileLines(file);
                        if (lines > MaxSourceFileLines)
                            violations.Add($"{file.Substring(root.Length + 1)} ({lines} lines)");
                    }
                }
                AssertTrue(violations.Count == 0,
                    $"Files exceeding {MaxSourceFileLines} lines: " + string.Join(", ", violations.Take(10)));
            });

            Run("Centralized version metadata stays synchronized across projects and compiled assembly", () =>
            {
                string expected = ManuGuide.ManuGuideVersion.AssemblyVersion;
                string addInCsproj = File.ReadAllText(Path.Combine(root, "Manuscript guide", "Manuscript guide.csproj"));
                var match = Regex.Match(addInCsproj, @"<ApplicationVersion>([^<]+)</ApplicationVersion>");
                AssertTrue(match.Success, "Missing <ApplicationVersion> in Manuscript guide.csproj");
                AssertEqual(expected, match.Groups[1].Value, "<ApplicationVersion> mismatch");
                AssertEqual(expected, typeof(DiagnosticRuleRegistry).Assembly.GetName().Version.ToString(),
                    "Compiled add-in assembly version mismatch");
            });

            RunCodebaseHygieneTests(root, csprojs);
        }
    }
}

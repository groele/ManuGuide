using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Services
{
    internal sealed partial class SubmissionPolicy
    {
        internal const int SectionLimit = 24;
        private readonly List<SubmissionSection> sections = new List<SubmissionSection>();
        internal IReadOnlyList<SubmissionSection> Sections => sections;
        internal CitationMode Citations { get; private set; }
        internal bool OrderedSections { get; private set; }
        internal bool ConfiguredOnly { get; private set; }
        // Match the canonical statements, including aliases, rather than their concise UI labels.
        internal string Signature => string.Join("\n", entries.Select(e => e.Statement));

        private void AddProfileEntry(string key, string statement, string label, int line)
        {
            if (entries.Exists(e => e.Key == key)) throw new InvalidDataException("同一稿件选项只能设置一次。");
            entries.Add(new Entry { Key = key, Line = line, Statement = statement, Label = label, Profile = true });
        }

        internal void AddOrder(int line)
        {
            AddProfileEntry("sections", "sections ordered", "按列出顺序核对章节", line);
            OrderedSections = true;
        }

        internal void AddConfiguredOnly(int line)
        {
            AddProfileEntry("checks", "checks configured", "仅提醒已要求的缺失项", line);
            ConfiguredOnly = true;
        }

        internal void AddCitations(string value, int line)
        {
            CitationMode mode;
            string label;
            switch (value)
            {
                case "numbered": mode = CitationMode.Numbered; label = "编号制"; break;
                case "author_year": mode = CitationMode.AuthorYear; label = "作者年份制"; break;
                case "manual": mode = CitationMode.Manual; label = "人工核对"; break;
                default: throw new InvalidDataException("引文模式支持 numbered、author_year 或 manual。");
            }
            AddProfileEntry("citations", "citations " + value, "引文 · " + label, line);
            Citations = mode;
        }

        internal void ValidateProfile()
        {
            if (!OrderedSections || sections.Count >= 2) return;
            var option = entries.First(e => e.Key == "sections");
            var error = new InvalidDataException($"第 {option.Line} 行：核对顺序至少需要两个章节。");
            error.Data["ScriptLine"] = option.Line;
            throw error;
        }

        internal void AddSection(string name, IReadOnlyList<string> aliases, int line)
        {
            if (sections.Count >= SectionLimit || aliases == null || aliases.Count > 8)
                throw new InvalidDataException("最多 24 个章节，每个章节最多另设 8 个别名。");
            var names = new List<string> { name };
            names.AddRange(aliases);
            var known = new HashSet<string>(sections.SelectMany(s => s.Aliases).Select(SubmissionSections.Normalize),
                StringComparer.OrdinalIgnoreCase);
            foreach (string item in names)
            {
                if (string.IsNullOrWhiteSpace(item) || item.Length > 80 || item != item.Trim() ||
                    item.Any(c => c == '|' || char.IsControl(c) || c == '\u2028' || c == '\u2029' ||
                        char.GetUnicodeCategory(c) == UnicodeCategory.Format))
                    throw new InvalidDataException("章节名和别名须为 1 至 80 个字符，不能含首尾空格、竖线或控制符。");
                JournalScriptFile.ValidateSource(item);
                string key = SubmissionSections.Normalize(item);
                if (string.IsNullOrEmpty(key) || !key.Any(char.IsLetterOrDigit))
                    throw new InvalidDataException("章节名或别名需含可识别的文字。");
                if (!known.Add(key)) throw new InvalidDataException("章节名或别名重复。每个标题只能归入一个章节。");
            }
            string Quote(string s) => "\"" + s.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
            string statement = "section " + Quote(name);
            if (aliases.Count != 0) statement += " [" + string.Join(", ", aliases.Select(Quote)) + "]";
            AddProfileEntry("section-" + sections.Count, statement, "必需章节 · " + name, line);
            entries[entries.Count - 1].BlindLabel = $"必需章节 {sections.Count + 1}";
            sections.Add(new SubmissionSection(names));
        }
    }
}

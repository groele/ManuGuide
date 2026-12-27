using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Services
{
    internal enum CitationMode { Numbered, AuthorYear, Manual }

    internal sealed class SubmissionSection
    {
        internal string Name => Aliases[0];
        internal IReadOnlyList<string> Aliases { get; }
        internal SubmissionSection(List<string> names) { Aliases = names.AsReadOnly(); }
    }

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

    // A template is a starting point. Materialize a copy in the journal's own
    // script so future releases cannot silently change saved requirements.
    internal sealed class ManuscriptProfile
    {
        internal string Title { get; }
        internal string Description { get; }
        internal string Source { get; }

        private ManuscriptProfile(string title, string description, string source)
        {
            Title = title;
            Description = description;
            Source = source.Replace("\n", "\r\n");
        }

        public override string ToString() => Title;

        private const string Intro = "section \"引言\" [\"Introduction\", \"绪论\", \"背景\", \"Background\"]\n";
        private const string Conclusion = "section \"结论\" [\"Conclusion\", \"Conclusions\", \"总结\", \"总结与展望\", \"Conclusions and outlook\"]\n";
        private const string Methods = "section \"方法\" [\"Methods\", \"Materials and methods\", \"Methodology\", \"Experimental section\", \"材料与方法\", \"实验方法\", \"研究方法\"]\n";
        private const string Results = "section \"结果\" [\"Results\", \"研究结果\", \"实验结果\", \"Findings\"]\n";
        private const string Discussion = "section \"讨论\" [\"Discussion\", \"分析与讨论\"]\n";

        internal static readonly IReadOnlyList<ManuscriptProfile> Choices = Array.AsReadOnly(new[] {
            new ManuscriptProfile("空白方案", "沿用通用核验。之后可以自行设置规则、版式、章节和引文格式。", ""),
            new ManuscriptProfile("研究论文 · 分章式", "引言、方法、结果、讨论。按顺序检查，采用编号制引文。",
                "citations numbered\nchecks configured\n" + Intro + Methods + Results + Discussion + "sections ordered"),
            new ManuscriptProfile("研究论文 · 合并结果与讨论", "引言、方法、结果与讨论、结论。方法可后置，采用编号制引文。",
                "citations numbered\nchecks configured\n" + Intro + Methods +
                "section \"结果与讨论\" [\"Results and discussion\", \"Results & discussion\", \"结果和讨论\"]\n" + Conclusion),
            new ManuscriptProfile("综述 · 专题式", "引言与结论，中间主题自定。按首位作者姓氏和年份核对引文。",
                "citations author_year\nchecks configured\n" + Intro + Conclusion + "sections ordered"),
            new ManuscriptProfile("系统综述 · 分章式", "引言、方法、结果、讨论。按顺序检查，采用作者年份制引文。",
                "citations author_year\nchecks configured\n" + Intro + Methods + Results + Discussion + "sections ordered"),
            new ManuscriptProfile("学位论文 · 中英文章节", "绪论、结论。中间各章按实际题目补充，采用编号制引文。",
                "citations numbered\nchecks configured\n" + Intro + Conclusion + "sections ordered"),
            new ManuscriptProfile("短评与通讯 · 自由结构", "不预设必需章节。摘要和声明按另行指定的要求检查，引文留给作者核对。",
                "citations manual\nchecks configured")
        });
    }
}

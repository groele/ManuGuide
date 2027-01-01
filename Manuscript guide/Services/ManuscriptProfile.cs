using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Manuscript_guide.Services
{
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

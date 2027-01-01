using System;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Services
{
    internal sealed class SubmissionCheck
    {
        internal SubmissionLevel Level { get; }
        internal string Title { get; }
        internal string Detail { get; }
        internal string Target { get; }
        internal string BlindTitle { get; }
        internal string BlindDetail { get; }
        internal string RuleId { get; }
        internal int Instance { get; }
        internal string CheckId => RuleId + "." + Instance.ToString(CultureInfo.InvariantCulture);
        internal string Label => Level == SubmissionLevel.Attention ? "优先核对" :
            Level == SubmissionLevel.Unknown ? "未核验" : Level == SubmissionLevel.Review ? "待确认" : "信息";

        internal SubmissionCheck(SubmissionLevel level, string title, string detail, string target = null,
            string blindTitle = null, string ruleId = null, int instance = 1, string blindDetail = null)
        {
            if (instance < 1 || ruleId != null && (ruleId.Length == 0 || ruleId.Length > 80 ||
                ruleId[0] < 'a' || ruleId[0] > 'z' ||
                ruleId.Any(c => !(c >= 'a' && c <= 'z' || c >= '0' && c <= '9' || c == '.' || c == '-'))))
                throw new ArgumentException("无效的核验项目编号。");
            RuleId = ruleId;
            Instance = instance;
            BlindDetail = blindDetail;
            BlindTitle = blindTitle;
            Level = level;
            Title = title;
            Detail = detail;
            if (!string.IsNullOrWhiteSpace(target) && target.Length <= 100 && !target.Any(char.IsControl))
                Target = target;
        }

        internal SubmissionCheck WithRule(string ruleId, int instance = 1) =>
            new SubmissionCheck(Level, Title, Detail, Target, BlindTitle, ruleId, instance, BlindDetail);

        // Only this adapter needs to know the fixed titles returned by the Word
        // host. It cannot expose an unknown host label or detail in a blind report.
        internal static string HostRule(string title)
        {
            switch (title)
            {
                case "正文读取范围": return "word.scope";
                case "保存状态": return "word.saved";
                case "正文未决修订": return "word.revisions";
                case "修订开关": return "word.track-changes";
                case "文档批注": return "word.comments";
                case "校对标记书签": return "word.bookmarks";
                case "校对标记书签检查范围": return "word.bookmarks.scope";
                case "正文行内对象": return "word.inline";
                case "正文行内对象检查范围": return "word.inline.scope";
                case "正文浮动对象": return "word.floating";
                case "正文浮动对象检查范围": return "word.floating.scope";
                case "文档作者属性": return "word.identity";
                case "保存时删除个人信息": return "word.privacy";
                default: return null;
            }
        }
    }
}

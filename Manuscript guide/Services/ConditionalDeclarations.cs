using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Applicability is supplied by the author. The text can supply clues, never
    // a decision about the study design or the validity of a declaration.
    internal static class ConditionalDeclarations
    {
        private const int TextLimit = 2000000, ParagraphLimit = 50000, LineLimit = 16384;
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        private static readonly char[] Separators = { ':', '：', '—', '–', '\t' };

        [Flags]
        private enum Item { None = 0, Human = 1, Consent = 2, Animal = 4, Trial = 8, Data = 16, Publication = 32 }

        private sealed class Check
        {
            internal readonly Item Item;
            internal readonly string Rule, Title;
            internal int Found, Heading, Unclear;
            internal string Anchor;

            internal Check(Item item, string rule, string title)
            {
                Item = item;
                Rule = "declaration." + rule;
                Title = title;
            }

            internal void Record(string line, int paragraph, bool heading, bool clear, bool questionable)
            {
                if (heading && Heading == 0) Heading = paragraph;
                if (questionable && Unclear == 0) Unclear = paragraph;
                if (clear && Found == 0) Found = paragraph;
                if (Anchor == null || (questionable && paragraph == Unclear) ||
                    (Unclear == 0 && paragraph == Found))
                {
                    int length = Math.Min(80, line.Length);
                    if (length > 0 && char.IsHighSurrogate(line[length - 1])) length--;
                    Anchor = line.Substring(0, length);
                }
            }

            internal SubmissionCheck Result(bool incomplete)
            {
                if (incomplete)
                    return new SubmissionCheck(SubmissionLevel.Unknown, Title,
                        "可见正文为空、超出核验范围或未完整读取。请在原稿中人工复核。", ruleId: Rule);
                int at = Unclear > 0 ? Unclear : Found > 0 ? Found : Heading;
                string position = at > 0 ? $"可见文字第 {at} 段。" : "";
                if (Unclear > 0)
                    return new SubmissionCheck(SubmissionLevel.Review, Title, position +
                        "含否定、豁免、占位或待定表述，请核对适用条件及期刊要求。", Anchor, ruleId: Rule);
                if (Found > 0)
                    return new SubmissionCheck(SubmissionLevel.Info, Title, position +
                        "找到声明线索。请人工核对内容及适用性。", Anchor, ruleId: Rule);
                return new SubmissionCheck(SubmissionLevel.Attention, Title, position +
                    (Heading > 0 ? "仅见标题或内容不足。" : "可识别的正文中未找到明确线索。") +
                    (Item == Item.Trial ? "请核对注册平台和登记号。" : "请核对原稿及投稿系统。"), Anchor, ruleId: Rule);
            }
        }

        internal static List<SubmissionCheck> Inspect(string text, SubmissionPolicy policy, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var rows = new List<SubmissionCheck>();
            if (policy == null || !policy.HasStudy) return rows;
            var active = new List<Check>(6);
            void Add(string key, string title, Item item, bool implied = false)
            {
                bool specified = policy.StudyFactors.TryGetValue(key, out var choice);
                if (!specified && !implied) return;
                bool conflict = choice == "no" && (implied || item == Item.Data && policy.RequireData);
                if (choice == "unknown" || conflict)
                {
                    rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, title,
                        conflict ? "“不适用”与稿件类型或期刊必选要求冲突。请核实设置。" :
                        "尚未确认是否适用，请先核实研究情况。", ruleId: "declaration." + key));
                    return;
                }
                if (choice == "no")
                {
                    rows.Add(new SubmissionCheck(SubmissionLevel.Info, title,
                        "按所选条件不适用，未检查此项。", ruleId: "declaration." + key));
                    return;
                }
                active.Add(new Check(item, key, title));
                if (item == Item.Human) active.Add(new Check(Item.Consent, "consent", "参与研究知情同意"));
            }

            Add("humans", "人体研究伦理审批", Item.Human);
            Add("animals", "动物研究伦理审批", Item.Animal);
            Add("clinical", "临床试验注册", Item.Trial, policy.ArticleType == "clinical_trial");
            Add("publication", "发表同意", Item.Publication, policy.ArticleType == "case_report");
            Add("data", "数据可用性", Item.Data);
            if (active.Count == 0)
            {
                if (rows.Count == 0)
                    rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, "声明适用性",
                        "仅有稿件类型。请确认需核对的研究条件。", ruleId: "declaration.article"));
                return rows;
            }

            bool complete;
            try { complete = Scan(text, active, token); }
            catch (RegexMatchTimeoutException) { complete = false; }
            token.ThrowIfCancellationRequested();
            foreach (var check in active) rows.Add(check.Result(!complete));
            return rows;
        }

        private static bool Scan(string text, List<Check> checks, CancellationToken token)
        {
            if (string.IsNullOrEmpty(text) || text.Length > TextLimit) return false;
            int number = 0;
            bool any = false;
            Item pending = Item.None;
            for (int pos = 0; pos < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                if (++number > ParagraphLimit) return false;
                int end = text.IndexOfAny(Breaks, pos);
                if (end < 0) end = text.Length;
                if (end - pos > LineLimit) return false;
                var line = text.Substring(pos, end - pos).Trim();
                pos = end + 1;
                if (pos < text.Length && text[end] == '\r' && text[pos] == '\n') pos++;
                if (line.Length == 0) continue;
                int cut = line.IndexOfAny(Separators, 0, Math.Min(line.Length, 160));
                string label = cut < 0 ? line : line.Substring(0, cut);
                string key = label.Length > 160 ? "" : SubmissionSections.HeadingKey(label.TrimEnd('.', '。'));
                if (SubmissionSections.IsEnd(key)) break;
                any = true;
                var heading = Heading(key);
                Item context = heading != Item.None || SubmissionStructure.IsClosingPart(key) ? heading : pending;
                pending = Item.None;
                if (heading != Item.None && !SubmissionSections.ContentsLine(line))
                {
                    foreach (var check in checks)
                        if ((check.Item & heading) != 0) check.Record(line, number, true, false, false);
                    if (cut < 0 || string.IsNullOrWhiteSpace(line.Substring(cut + 1)))
                    {
                        pending = heading;
                        continue;
                    }
                }
                if (context == Item.None && !Signal.IsMatch(line)) continue;
                foreach (var check in checks)
                {
                    // A combined heading cannot supply the subject of two separate
                    // decisions. The body must say which decision was made.
                    bool labeled = check.Item == context;
                    if (!labeled && !Cue(check.Item, line)) continue;
                    bool risky = Doubt.IsMatch(line);
                    bool evidence = !risky && Supported(check.Item, line);
                    if (risky || evidence) check.Record(line, number, false, evidence, risky);
                }
            }
            return any;
        }

        private static Item Heading(string key)
        {
            switch (key)
            {
                case "ETHICS APPROVAL AND CONSENT TO PARTICIPATE": case "伦理审批与知情同意":
                    return Item.Human | Item.Consent;
                case "ETHICS": case "ETHICS APPROVAL": case "ETHICS STATEMENT": case "ETHICAL APPROVAL":
                case "ETHICS DECLARATION": case "HUMAN ETHICS": case "HUMAN ETHICS APPROVAL":
                case "伦理审批": case "伦理声明": case "伦理批准": case "伦理审查": case "人体研究伦理审批":
                    return Item.Human;
                case "INFORMED CONSENT": case "CONSENT TO PARTICIPATE": case "INFORMED CONSENT STATEMENT":
                case "知情同意": case "知情同意声明": case "参与研究知情同意":
                    return Item.Consent;
                case "ANIMAL ETHICS": case "ANIMAL ETHICS APPROVAL": case "ANIMAL ETHICS STATEMENT":
                case "动物伦理": case "动物伦理审批": case "动物实验伦理":
                    return Item.Animal;
                case "TRIAL REGISTRATION": case "REGISTRATION": case "CLINICAL TRIAL REGISTRATION":
                case "TRIAL REGISTRATION NUMBER": case "临床试验注册": case "试验注册": case "注册号":
                    return Item.Trial;
                case "CONSENT FOR PUBLICATION": case "PUBLICATION CONSENT": case "CONSENT TO PUBLISH":
                case "发表同意": case "发表知情同意": case "出版同意": case "发表同意声明":
                    return Item.Publication;
                case "DATA AVAILABILITY": case "DATA AVAILABILITY STATEMENT": case "DATA AND CODE AVAILABILITY":
                case "AVAILABILITY OF DATA AND MATERIALS": case "DATA AND MATERIALS AVAILABILITY":
                case "AVAILABILITY OF DATA": case "DATA SHARING STATEMENT": case "数据可用性": case "数据共享声明":
                case "数据可用性声明": case "数据与材料可用性": case "数据获取":
                    return Item.Data;
                default: return Item.None;
            }
        }

        private static Regex Pattern(string source) => new Regex(source,
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase | RegexOptions.Compiled, TimeSpan.FromMilliseconds(150));

        private static readonly Regex Signal = Pattern(
            @"ethic|institutional review board|\b(?:irb|iacuc)\b|animal|consent|registr|registered|clinicaltrials|data|伦理|同意|数据|注册|登记|动物");
        private static readonly Regex Animal = Pattern(
            @"\b(?:animals?|iacuc|animal care and use)\b|动物");
        private static readonly Regex Ethics = Pattern(
            @"\b(?:ethics?|ethical|institutional review board|irb|iacuc|animal care and use committee)\b|伦理|动物实验委员会");
        private static readonly Regex Approval = Pattern(
            @"\b(?:approved|authori[sz]ed|cleared|endorsed)\b" +
            @"|\b(?:approval|clearance|permission)\b.{0,48}\b(?:granted|obtained|received)\b" +
            @"|\b(?:received|obtained|granted)\b.{0,48}\b(?:approval|clearance|permission)\b" +
            @"|批准|核准|获批|审(?:查|批)通过|通过.{0,30}伦理审查|伦理委员会.{0,20}(?:通过|同意)");
        private static readonly Regex Consent = Pattern(
            @"\b(?:informed consent|written consent|consent to participate|consent for participation|participants? (?:gave|provided|signed) consent)\b|知情同意|同意参与");
        private static readonly Regex Publication = Pattern(
            @"\b(?:consent|permission|authori[sz]ation)\b.{0,90}\b(?:publication|publish|publishing)\b|\bpublication consent\b|(?:发表|出版|刊登).{0,20}同意|同意.{0,20}(?:发表|出版|刊登)");
        private static readonly Regex Agreed = Pattern(
            @"\b(?:obtained|given|provided|signed|gave|granted|secured|agreed|consented)\b|签署|签订|同意参与|同意发表|已同意|已取得|已获|均同意|取得了|征得|获得.{0,32}同意");
        private static readonly Regex Registration = Pattern(
            @"\b(?:registered|trial registration|registration number|clinicaltrials\.gov)\b|试验注册|已注册|注册号|登记号");
        private static readonly Regex Identifier = Pattern(
            @"(?<![a-z0-9])(?:NCT(?!0{8})[0-9]{8}|ISRCTN(?!0{8})[0-9]{8}|ChiCTR(?:-[a-z]{2,8}-)?[0-9]{8,12}|ACTRN[0-9]{14}|EudraCT\s*[0-9]{4}-[0-9]{6}-[0-9]{2})(?![a-z0-9])");
        private static readonly Regex Data = Pattern(@"\b(?:data|dataset|datasets)\b|数据");
        private static readonly Regex Access = Pattern(
            @"\b(?:available (?:at|in|from|on|upon|through|via|by|under)|publicly available|deposited|archived|accessible (?:at|in|from|through|via)|provided (?:in|as)|shared (?:on|upon|at|via)|can be (?:accessed|obtained|downloaded))\b|https?://|doi:\s*10\.|可.{0,22}(?:获取|获得|访问|下载|提供)|已(?:公开|存储|存放|上传|存档)|可用数据见");
        private static readonly Regex Doubt = Pattern(
            @"\b(?:not|never|without|pending|waiv(?:ed|er)|exempt(?:ed|ion)?|denied|unavailable|declined|rejected|TBD|TODO|FIXME|XXX+|N/A)\b" +
            @"|\bno\s+(?:(?:ethical|ethics|written|informed|patient|participant|clinical|trial)\s+){0,3}(?:approval|consent|data|registration|review)\b" +
            @"|\b(?:please (?:insert|enter|provide)|click or tap here|to be (?:confirmed|provided|obtained|added))\b" +
            @"|\[(?:insert|enter|add|provide|name of|approval number|xxx|\?)[^\]]{0,70}\]|_{3,}|\?{2,}" +
            @"|尚未|尚待|没有|未予|不予|未获|未取|未签|未注册|未登记|未得到|未经|未通过|未批准|未提供|不适用|不涉及|无需|豁免|免除|待(?:补|填|定|批|确认|注册|审批)|请(?:填写|补充|提供)|暂无|无法(?:提供|获取)|不(?:公开|提供|共享)");

        private static bool Cue(Item item, string line)
        {
            switch (item)
            {
                case Item.Human: return Ethics.IsMatch(line) && !Animal.IsMatch(line);
                case Item.Animal: return Animal.IsMatch(line) && Ethics.IsMatch(line);
                case Item.Consent: return Consent.IsMatch(line) && !Publication.IsMatch(line);
                case Item.Publication: return Publication.IsMatch(line);
                case Item.Trial: return Registration.IsMatch(line);
                case Item.Data: return Data.IsMatch(line) && Access.IsMatch(line);
                default: return false;
            }
        }

        private static bool Supported(Item item, string line)
        {
            switch (item)
            {
                case Item.Human: return !Animal.IsMatch(line) && Approval.IsMatch(line);
                case Item.Animal: return Approval.IsMatch(line);
                case Item.Consent: return !Publication.IsMatch(line) && Agreed.IsMatch(line);
                case Item.Publication: return Agreed.IsMatch(line);
                case Item.Trial: return Identifier.IsMatch(line);
                case Item.Data: return Access.IsMatch(line);
                default: return false;
            }
        }
    }
}

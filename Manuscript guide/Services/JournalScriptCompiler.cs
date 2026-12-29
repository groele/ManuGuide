using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace Manuscript_guide.Services
{
    // Each statement is local to its line. Named lists contain literal strings
    // only. There is no expansion inside a string and no recursive evaluation.
    internal static class JournalScriptCompiler
    {
        internal const int MaxSourceLength = 32768;
        internal const int MaxRules = JournalStandards.RuleLimit;
        internal const string Example =
            "set latin = [\"in situ\", \"ex situ\"]\r\n" +
            "rule \"拉丁短语\" $latin -> keep italic word nocase fix note \"拉丁短语使用斜体。\"\r\n" +
            "rule \"缩略语\" [\"shg\", \"afm\"] -> upper upright word nocase fix note \"缩略语使用大写正体。\"\r\n" +
            "rule \"图号引用\" \"as shown in Fig.\" -> \"as shown in Figure\" word fix";

        internal static List<JournalRule> Compile(string source, bool allowFix) =>
            CompilePlan(source, allowFix, out _);

        internal static List<JournalRule> CompilePlan(string source, bool allowFix, out SubmissionPolicy policy)
        {
            policy = new SubmissionPolicy();
            var rules = new List<JournalRule>();
            if (string.IsNullOrEmpty(source)) return rules;
            if (source.Length > MaxSourceLength)
            {
                int at = 1;
                for (int i = 0; i < MaxSourceLength; ++i)
                    if (source[i] == '\r' || (source[i] == '\n' && (i == 0 || source[i - 1] != '\r'))) ++at;
                throw new InvalidDataException($"第 {at} 行：脚本超过 {MaxSourceLength} 个 UTF-16 代码单元。");
            }

            var lists = new Dictionary<string, List<string>>(StringComparer.Ordinal);
            using (var input = new StringReader(source))
            {
                string text;
                int number = 0;
                while ((text = input.ReadLine()) != null)
                {
                    ++number;
                    try { new Line(text).Read(number, lists, rules, allowFix, policy); }
                    catch (InvalidDataException error)
                    {
                        var diagnostic = new InvalidDataException($"第 {number} 行：{error.Message}", error);
                        diagnostic.Data["ScriptLine"] = number;
                        throw diagnostic;
                    }
                }
            }
            policy.ValidateProfile();
            return rules;
        }

        private sealed class Line
        {
            private readonly string text;
            private int cursor;

            internal Line(string text) { this.text = text; }

            private char Peek()
            {
                while (cursor < text.Length && (text[cursor] == ' ' || text[cursor] == '\t')) ++cursor;
                return cursor == text.Length || text[cursor] == '#' ? '\0' : text[cursor];
            }

            private bool Take(char value)
            {
                if (Peek() != value) return false;
                ++cursor;
                return true;
            }

            private string Identifier()
            {
                char first = Peek();
                if (!char.IsLetter(first) && first != '_') throw new InvalidDataException("应为名称或选项。");
                int start = cursor++;
                while (cursor < text.Length && (char.IsLetterOrDigit(text[cursor]) || text[cursor] == '_')) ++cursor;
                return text.Substring(start, cursor - start);
            }

            private string Quoted()
            {
                if (!Take('"')) throw new InvalidDataException("文字应放在英文双引号中。");
                var value = new StringBuilder();
                while (cursor < text.Length)
                {
                    char c = text[cursor++];
                    if (c == '"') return value.ToString();
                    if (c != '\\') { value.Append(c); continue; }
                    if (cursor == text.Length) break;
                    switch (text[cursor++])
                    {
                        case '"': value.Append('"'); break;
                        case '\\': value.Append('\\'); break;
                        case '/': value.Append('/'); break;
                        case 'u':
                            if (text.Length - cursor < 4 || !ushort.TryParse(text.Substring(cursor, 4),
                                NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code))
                                throw new InvalidDataException("Unicode 转义应为反斜杠、u 和四位十六进制数字。");
                            value.Append((char)code);
                            cursor += 4;
                            break;
                        default: throw new InvalidDataException("不支持此转义，请使用双引号、反斜杠、斜杠或 Unicode 转义。");
                    }
                }
                throw new InvalidDataException("字符串缺少结束双引号。");
            }

            private List<string> ListLiteral()
            {
                if (!Take('[')) throw new InvalidDataException("词表应以 [ 开始。");
                var list = new List<string>();
                do
                {
                    if (list.Count == MaxRules) throw new InvalidDataException($"一个词表最多包含 {MaxRules} 项。");
                    string value = Quoted();
                    if (string.IsNullOrWhiteSpace(value)) throw new InvalidDataException("词表项不能为空。");
                    list.Add(value);
                } while (Take(','));
                if (!Take(']')) throw new InvalidDataException("词表应使用英文逗号分隔，并以 ] 结束。");
                return list;
            }

            internal void Read(int number, Dictionary<string, List<string>> lists, List<JournalRule> rules, bool allowFix, SubmissionPolicy policy)
            {
                if (text.IndexOf('\0') >= 0 || text.IndexOf('\u2028') >= 0 || text.IndexOf('\u2029') >= 0)
                    throw new InvalidDataException("脚本含无效分隔符，请使用普通换行。");
                if (Peek() == '\0') return;
                string directive = Identifier();
                if (directive == "file" || directive == "study" || directive == "article")
                {
                    string key = Identifier();
                    if (directive == "file")
                    {
                        string Integer()
                        {
                            Peek();
                            int start = cursor;
                            while (cursor < text.Length && text[cursor] >= '0' && text[cursor] <= '9') ++cursor;
                            if (start == cursor) throw new InvalidDataException("请填写材料最少和最多份数。");
                            return text.Substring(start, cursor - start);
                        }
                        policy.AddFile(key, Integer(), Integer(), number);
                    }
                    else if (directive == "study") policy.AddStudy(key, Identifier(), number);
                    else policy.AddArticle(key, number);
                    if (Peek() != '\0') throw new InvalidDataException("交稿材料或研究条件后存在多余内容。");
                    return;
                }
                if (directive == "section")
                {
                    string name = Quoted();
                    var aliases = Peek() == '[' ? ListLiteral() : new List<string>();
                    if (Peek() != '\0') throw new InvalidDataException("章节名后仅支持一个别名列表。");
                    policy.AddSection(name, aliases, number);
                    return;
                }
                if (directive == "sections" || directive == "citations" || directive == "checks")
                {
                    string mode = Identifier();
                    if (Peek() != '\0') throw new InvalidDataException("稿件选项后存在多余内容。");
                    if (directive == "citations") policy.AddCitations(mode, number);
                    else if (directive == "sections" && mode == "ordered") policy.AddOrder(number);
                    else if (directive == "checks" && mode == "configured") policy.AddConfiguredOnly(number);
                    else throw new InvalidDataException("请使用 sections ordered 或 checks configured。");
                    return;
                }
                if (directive == "limit" || directive == "require" || directive == "scope")
                {
                    string key = Identifier();
                    string argument = null;
                    if (directive == "limit")
                    {
                        Peek();
                        int start = cursor;
                        while (cursor < text.Length && text[cursor] >= '0' && text[cursor] <= '9') ++cursor;
                        argument = text.Substring(start, cursor - start);
                    }
                    if (Peek() != '\0') throw new InvalidDataException("期刊要求存在多余或格式错误的内容。");
                    policy.Add(directive, key, argument, number);
                    return;
                }
                if (directive == "set")
                {
                    string name = Identifier();
                    if (lists.ContainsKey(name)) throw new InvalidDataException("词表名称重复。");
                    if (!Take('=')) throw new InvalidDataException("词表名称后缺少等号。");
                    var values = ListLiteral();
                    if (Peek() != '\0') throw new InvalidDataException("词表结束后有多余内容。");
                    // Reject invalid entries even in lists that are not yet referenced.
                    foreach (string value in values)
                        JournalStandards.ValidateRule(new JournalRule { Category = "词表", Source = value });
                    lists.Add(name, values);
                    return;
                }
                if (directive != "rule") throw new InvalidDataException("支持 set、rule、limit、require、scope、section、sections、citations、file、article、study 和 checks。");
                string category = Quoted();
                List<string> terms;
                if (Take('$'))
                {
                    if (!lists.TryGetValue(Identifier(), out terms))
                        throw new InvalidDataException("词表尚未定义，请先使用 set 声明。");
                }
                else terms = Peek() == '[' ? ListLiteral() : new List<string> { Quoted() };
                if (terms.Count > MaxRules - rules.Count)
                    throw new InvalidDataException($"脚本展开后最多允许 {MaxRules} 条规则。");
                if (Peek() != '-' || cursor + 1 >= text.Length || text[cursor + 1] != '>')
                    throw new InvalidDataException("原写法后缺少 ->。");
                cursor += 2;

                string action = null, literal = null;
                List<string> replacements = null;
                if (Peek() == '[')
                {
                    replacements = ListLiteral();
                    if (terms.Count != replacements.Count) throw new InvalidDataException("原写法与推荐写法两个列表的项数必须相同。");
                }
                else if (Peek() == '"')
                {
                    literal = Quoted();
                    if (string.IsNullOrWhiteSpace(literal)) throw new InvalidDataException("推荐写法不能为空，保留原文请使用 keep。");
                }
                else
                {
                    action = Identifier();
                    if (action != "keep" && action != "upper" && action != "lower" && action != "canonical")
                        throw new InvalidDataException("操作应为 keep、upper、lower、canonical 或带双引号的推荐写法。");
                }

                bool? italic = null, wholeWord = null, matchCase = null;
                bool fix = false;
                string note = null;
                while (Peek() != '\0')
                {
                    string option = Identifier();
                    switch (option)
                    {
                        case "italic": case "upright":
                            if (italic.HasValue) throw new InvalidDataException("斜体与正体选项重复或冲突。");
                            italic = option == "italic";
                            break;
                        case "word": case "part":
                            if (wholeWord.HasValue) throw new InvalidDataException("整词与部分匹配选项重复或冲突。");
                            wholeWord = option == "word";
                            break;
                        case "case": case "nocase":
                            if (matchCase.HasValue) throw new InvalidDataException("大小写匹配选项重复或冲突。");
                            matchCase = option == "case";
                            break;
                        case "fix":
                            if (fix) throw new InvalidDataException("fix 只能指定一次。");
                            fix = true;
                            break;
                        case "note":
                            if (note != null) throw new InvalidDataException("note 只能指定一次。");
                            note = Quoted();
                            break;
                        default: throw new InvalidDataException("未知规则选项。");
                    }
                }

                bool casing = action != null && action != "keep";
                if (casing && matchCase == true) throw new InvalidDataException("大小写规范必须使用 nocase，请去掉 case。");
                if (fix && action == "keep" && !italic.HasValue)
                    throw new InvalidDataException("keep 仅作提示时不能指定 fix，请指定样式或去掉 fix。");

                bool caseSensitive = matchCase ?? !casing;
                // Distinct case-sensitive terms may share a spelling under nocase.
                // Check each expansion where it is used, never its target list.
                if (terms.Count > 1)
                {
                    var seen = new HashSet<string>(caseSensitive ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);
                    foreach (string term in terms)
                        if (!seen.Add(term)) throw new InvalidDataException(
                            caseSensitive ? "同一条规则中有重复的原写法。" : "忽略大小写后，同一条规则中有重复的原写法。");
                }
                string prefix = "script:" + number.ToString(CultureInfo.InvariantCulture) + ":";
                for (int i = 0; i < terms.Count; ++i)
                {
                    string original = terms[i];
                    string target = action == "upper" ? original.ToUpperInvariant() :
                        action == "lower" ? original.ToLowerInvariant() :
                        action == "canonical" ? original : action == "keep" ? "" :
                        replacements != null ? replacements[i] : literal;
                    var rule = new JournalRule
                    {
                        ScriptLine = number, Id = prefix + (i + 1).ToString(CultureInfo.InvariantCulture),
                        Category = category, Source = original, Replacement = target,
                        Note = note ?? "", Enabled = true, Italic = italic, WholeWord = wholeWord ?? true,
                        MatchCase = caseSensitive, AllowFix = fix
                    };
                    // The same invalid edit must fail both a preview and an authorized
                    // compilation. Never let the permission switch hide a syntax error.
                    JournalStandards.ValidateRule(rule);
                    rule.AllowFix = fix && allowFix;
                    rules.Add(rule);
                }
            }
        }
    }
}

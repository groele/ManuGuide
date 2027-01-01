using System.Collections.Generic;

namespace Manuscript_guide.Services
{
    public enum AutoFixPolicy
    {
        Safe,
        PreviewOnly,
        ManualOnly
    }

    public sealed class DiagnosticRuleDefinition
    {
        public DiagnosticRuleDefinition(
            string moduleType,
            string ruleId,
            string title,
            string description,
            bool defaultEnabled = true,
            AutoFixPolicy autoFixPolicy = AutoFixPolicy.Safe)
        {
            ModuleType = moduleType;
            RuleId = ruleId;
            Title = title;
            Description = description;
            DefaultEnabled = defaultEnabled;
            AutoFixPolicy = autoFixPolicy;
        }

        public string ModuleType { get; private set; }
        public string RuleId { get; private set; }
        public string Title { get; private set; }
        public string Description { get; private set; }
        public bool DefaultEnabled { get; private set; }
        public AutoFixPolicy AutoFixPolicy { get; private set; }

        public string Key
        {
            get { return ModuleType + "." + RuleId; }
        }
    }

    public static class DiagnosticRuleRegistry
    {
        private static readonly List<DiagnosticRuleDefinition> Rules = new List<DiagnosticRuleDefinition>
        {
            new DiagnosticRuleDefinition("global", "filter_references_and_citations", "过滤引用与参考文献区域", "保护 Word 域（含 Zotero、EndNote、Mendeley 引用和超链接），再用 References/Bibliography/参考文献标题兜底。开启后，检测、标记、替换、修复、清理和格式规范化都不会作用于这些区域。"),
            new DiagnosticRuleDefinition("global", "skip_latex_formula_regions", "跳过 LaTeX 公式模块", "在所有检测、标记、替换和改写功能中跳过 LaTeX 公式、Word 原生公式对象和 MathType 公式对象，避免误改公式内容并提升长文档处理速度。"),
            new DiagnosticRuleDefinition("global", "mark_skipped_formula_regions", "标记已跳过的 LaTeX 公式区域", "使用插件专属高亮标记被保护的公式区域，便于检查；清除插件标记时可一键移除，不影响用户手动高亮。", false),
            new DiagnosticRuleDefinition("global", "preserve_user_highlights", "清除时保护用户手动标记", "执行清除插件痕迹时，仅清除带有插件书签且能确认归属的标记，保留手动高亮和批注。"),
            new DiagnosticRuleDefinition("global", "auto_backup_before_bulk_fix", "一键修复前自动备份", "在本稿专属目录建立操作恢复点。普通 DOCX 可保留未保存的编辑。备份失败时停止批量修复。"),
            new DiagnosticRuleDefinition("global", "point_before_format", "应用排版前建立恢复点", "对已保存到本机的普通 DOCX，在应用选区或全文排版前保留副本，包含未保存的编辑。"),
            new DiagnosticRuleDefinition("global", "point_before_restore", "恢复稿件前建立恢复点", "恢复当前本地 DOCX 的备份或本机历史节点前保留当前稿。按原路径找回其他稿件时不备份当前文档。"),

            new DiagnosticRuleDefinition("punc", "fullwidth_punctuation", "全角标点识别", "识别英文论文中误用的中文全角逗号、句号、分号和冒号。"),
            new DiagnosticRuleDefinition("punc", "punctuation_spacing", "半角标点后空格", "识别英文半角逗号、分号、冒号、问号、感叹号后缺失空格的情况。"),
            new DiagnosticRuleDefinition("punc", "greek_mu_encoding", "微符号编码规范化", "识别 Micro Sign (U+00B5)，建议统一为 Greek Mu (U+03BC)。"),
            new DiagnosticRuleDefinition("punc", "equation_spacing", "公式域前后空格", "检查 Word 公式域与前后英文/数字之间是否缺失半角空格。"),
            new DiagnosticRuleDefinition("punc", "equation_terminal_punctuation", "公式结尾标点", "检查公式作为句子结尾时是否遗漏句号、逗号等标点。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("punc", "degree_prime_homoglyph", "度符号与温度形近符规范", "将误用的阳性序数符 º (U+00BA)、圆圈符 ˚/∘ 及单字符 ℃/℉ 规范为标准度符号 ° (U+00B0) 与 °C/°F。"),

            new DiagnosticRuleDefinition("cap", "acronym_definition", "缩写首次定义", "检查缩写是否首次定义、是否重复定义、是否先使用后定义。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("cap", "casing_consistency", "大小写一致性", "根据全文多数派拼写判断术语大小写是否前后一致。", true, AutoFixPolicy.PreviewOnly),
            new DiagnosticRuleDefinition("cap", "crossref_capitalization", "图表/文献引用首字母", "检查 figure、table、fig.、eq.、ref. 等交叉引用是否应首字母大写。"),
            new DiagnosticRuleDefinition("cap", "physical_variable_casing_lock", "物理变量大小写保护", "在大小写一致性判断中保护 F、f、E、e 等物理/数学变量，避免被全局拼写多数派误改。"),
            new DiagnosticRuleDefinition("cap", "abstract_acronym_independence", "摘要与正文缩写独立定义", "检查摘要中定义但正文首次出现未重定义的缩写，以及摘要内定义后从未复用的单次缩写。", true, AutoFixPolicy.ManualOnly),

            new DiagnosticRuleDefinition("dash", "cjk_latin_spacing", "中文后接英文/数字空格", "检查中文字符后紧跟英文或数字时是否缺失半角空格。"),
            new DiagnosticRuleDefinition("dash", "latin_cjk_spacing", "英文/数字后接中文空格", "检查英文或数字后紧跟中文字符时是否缺失半角空格。"),
            new DiagnosticRuleDefinition("dash", "academic_hyphen_endash", "学术复合词横线", "检查特定学术复合短语是否应使用 en dash。", true, AutoFixPolicy.PreviewOnly),

            new DiagnosticRuleDefinition("data", "value_unit_spacing", "数值与单位空格", "检查 15nm、300K 等数值与物理单位之间是否缺失空格。"),
            new DiagnosticRuleDefinition("data", "scientific_notation", "科学计数法乘号", "检查 5.2x10^12、5.2*10^12 等是否应使用标准乘号 ×。"),
            new DiagnosticRuleDefinition("data", "from_range_expression", "from...to 范围表达", "检查 from 10-300 这类范围是否应改为 from 10 to 300。"),
            new DiagnosticRuleDefinition("data", "range_endash", "数值范围 en dash", "检查 10 - 300 或 10-300 是否应统一为紧凑 en dash。"),
            new DiagnosticRuleDefinition("data", "plus_minus_sign", "正负号 ±", "检查 +/- 是否应替换为标准正负号 ±。"),
            new DiagnosticRuleDefinition("data", "negative_minus_sign", "负号 −", "检查负数前的普通连字符是否应替换为排版减号 −。"),
            new DiagnosticRuleDefinition("data", "statistical_p_value", "统计 p 值规范", "检查 p = 0.000 或超出 [0, 1] 的异常统计 p 值、比较符两侧空格缺失，以及全文 p/P 大小写混用。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("data", "plus_minus_precision", "均值±误差小数位对齐", "检查 12.5 ± 0.34、15 ± 0.2 等主值与不确定度有效小数位数不匹配的问题。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("data", "percent_range_consistency", "百分号范围全文一致", "检查同一稿件中是否混用 10–20% 与 10%–20% 两种百分数范围写法。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("data", "thousand_separator_consistency", "千分位分隔符全文一致", "检查同一稿件大数表达是否混用千分位逗号（如 10,000）与无分隔写法（如 50000）。", true, AutoFixPolicy.ManualOnly),

            new DiagnosticRuleDefinition("ital", "latin_phrase_upright", "拉丁短语正体", "检查 in situ、in vitro、et al. 等拉丁短语是否被误设为斜体。"),
            new DiagnosticRuleDefinition("ital", "math_function_upright", "数学函数正体", "检查 sin、cos、exp、log 等函数名是否被误设为斜体。"),
            new DiagnosticRuleDefinition("ital", "existing_italics_review", "已存在斜体复核", "额外列出正文中所有已存在斜体文本，供人工复核。", false, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("ital", "variable_italic", "单字母变量斜体", "检查独立单字母物理/数学变量是否应设为斜体。", true, AutoFixPolicy.PreviewOnly),

            new DiagnosticRuleDefinition("sub", "unicode_subsup_to_native", "Unicode 角标识别与规范", "全文识别 MoSe₂、SiO₂、cm⁻² 等 Unicode 上下标字符；在 Word 原生角标规范下建议转为 ASCII + Word 原生格式，选择 Unicode 输出时跳过已符合要求的角标。"),
            new DiagnosticRuleDefinition("sub", "element_formula_subscript", "元素化学式数字下标", "识别 WSe2、MoS2、Bi2O2Se 等化学式并标注未下标化数字。"),
            new DiagnosticRuleDefinition("sub", "descriptive_subscript", "描述性物理角标", "检查 Eg、EF、kB、Vg 等描述性物理角标是否规范。"),
            new DiagnosticRuleDefinition("sub", "latex_inline_subsup", "LaTeX 行内上下标", "识别 E_g、T_{c}、x^2 等 LaTeX 风格行内上下标并转换为 Word 格式。"),

            new DiagnosticRuleDefinition("word", "data_plural_agreement", "data 复数谓语", "检查 data is/has/was 等主谓一致风险。", true, AutoFixPolicy.PreviewOnly),
            new DiagnosticRuleDefinition("word", "redundant_in_order_to", "in order to 精简", "建议将冗余的 in order to 精简为 to。"),
            new DiagnosticRuleDefinition("word", "redundant_as_is_shown", "as is shown in 精简", "建议将 as is shown in 精简为 as shown in。"),
            new DiagnosticRuleDefinition("word", "chinglish_companion_syntax", "中式伴随状语", "识别 with the increase of 等中式表达并给出替代表达。", true, AutoFixPolicy.ManualOnly),

            new DiagnosticRuleDefinition("cleanup", "repeated_spaces", "连续空格", "将正文中多余的连续半角空格合并为一个。"),
            new DiagnosticRuleDefinition("cleanup", "before_punctuation", "标点前空格", "清理正文标点前多余的半角空格。"),
            new DiagnosticRuleDefinition("cleanup", "unit_nbsp", "数值与单位不换行", "把数值和单位之间的普通空格换成不间断空格，以免分到两行。", false),
            new DiagnosticRuleDefinition("cleanup", "label_nbsp", "图表编号不换行", "把图表标签和编号之间的普通空格换成不间断空格。", false),

            new DiagnosticRuleDefinition("consistency", "duplicate_caption", "图表题注重号", "核对同类图表中重复的题注编号，补充图表单独计数。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "caption_sequence", "图表题注顺序", "核对题注编号是否倒序或跳号。仅检查已识别的题注之间的顺序。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "missing_caption", "引用缺少题注", "同类题注存在时，检查正文中引用的图表是否有对应题注。单独提交的图表请人工确认。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "uncited_caption", "题注未在正文引用", "同类正文引用存在时，检查已识别的题注是否被引用。请核对自动域和另附的正文。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "draft_placeholder", "交稿占位符", "提醒检查 TODO、TBD、[REF]、【待补充】等可能残留的草稿标记。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "broken_cross_reference", "交叉引用错误", "定位可见正文中的中英文 Word 引用源缺失及书签未定义提示。跳过受保护域。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "unpaired_marks", "括号与引号配对", "检查正文中疑似缺失、错序或不匹配的括号与引号。跳过含受保护片段的段落和不确定的数学表达。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "citation_first_order", "图表首次引用顺序", "核对正文中同类图表首次提及的编号是否按升序出现（如先提 Fig. 3 再提 Fig. 2）。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "figure_label_consistency", "图表引用写法一致", "核对正文句中同类英文图引用是否混用缩写与全称（如句中混用 Fig. 与 Figure，或 Fig. 与 Fig）。句首 Figure 保留不报。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "unit_variant_consistency", "单位写法全文一致", "核对同一稿件中是否混用同一物理单位的不同写法（如 mL/ml、μL/uL、h/hr/hours、min/minutes、s/sec、wt%/wt.%、rpm/r/min）。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "spelling_variant_consistency", "英美拼写全文一致", "核对同一稿件中是否混用常见学术词汇的美式与英式拼写（如 analyze/analyse、behavior/behaviour、center/centre、modeling/modelling 等）。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "citation_sequence_gap", "正文图表引用漏号", "当同类图表从编号 1 开始引用时，检查正文中是否存在跳号遗漏（如引用了 Fig. 1 和 Fig. 3 却遗漏 Fig. 2，或 Fig. S1 和 Fig. S3 遗漏 Fig. S2）。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "subfigure_sequence", "子图编号遗漏与漏引", "识别主图及支撑/补充材料图中的子图编号（如 Fig. 1a、Fig. 1(a, c)、Fig. S1a–c、图 1(a) 及图注中的 (a)(b)(c)），检查子图跳号、图注漏标及正文与图注子图不一致。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "equation_numbering", "公式编号与引用闭环", "核对独立公式行末编号（如 (1)、(2)、(S1)）的跳号、重号与倒序，检查正文公式引用（Eq. (1)、Equation 2、式(1)）是否缺失对应公式，以及引用写法是否全文统一。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "abstract_citation_ban", "摘要禁引文献与图表", "检查摘要（Abstract / 摘要）段落中是否违规出现文献引用角标（如 [1]）或图表引用（如 Fig. 1、图 1）。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "citation_bracket_format", "文献引用角标排序与压缩", "检查正文编号制文献角标是否存在乱序、重复或连续 3 个及以上未合并（如 [5, 2, 8] 应为 [2, 5, 8]，[1, 2, 3] 应为 [1–3]）。", true, AutoFixPolicy.ManualOnly),
            new DiagnosticRuleDefinition("consistency", "duplicate_bibliography_entry", "参考文献重复收录", "检查文末参考文献列表中是否存在 DOI 相同或题名高度重合的重复文献条目。", true, AutoFixPolicy.ManualOnly)
        };

        public static IEnumerable<DiagnosticRuleDefinition> AllRules
        {
            get { return Rules; }
        }

        public static IEnumerable<DiagnosticRuleDefinition> GetRulesForModule(string moduleType)
        {
            foreach (DiagnosticRuleDefinition rule in Rules)
            {
                if (rule.ModuleType == moduleType)
                {
                    yield return rule;
                }
            }
        }

        public static DiagnosticRuleDefinition Find(string moduleType, string ruleId)
        {
            foreach (DiagnosticRuleDefinition rule in Rules)
            {
                if (rule.ModuleType == moduleType && rule.RuleId == ruleId)
                {
                    return rule;
                }
            }

            return null;
        }

        public static DiagnosticRuleDefinition FindByKey(string key)
        {
            if (string.IsNullOrEmpty(key))
            {
                return null;
            }

            foreach (DiagnosticRuleDefinition rule in Rules)
            {
                if (rule.Key == key)
                {
                    return rule;
                }
            }

            return null;
        }

        public static string ResolveRuleId(string moduleType, string subtype)
        {
            if (string.IsNullOrEmpty(moduleType))
            {
                return subtype;
            }

            switch (moduleType)
            {
                case "punc":
                    if (subtype == "MissingSpaceAfterPunctuation") return "punc.punctuation_spacing";
                    if (subtype == "MicroSymbolEncoding") return "punc.greek_mu_encoding";
                    if (subtype == "EquationSpacing") return "punc.equation_spacing";
                    if (subtype == "EquationPunctuation") return "punc.equation_terminal_punctuation";
                    if (subtype == "DegreeHomoglyph") return "punc.degree_prime_homoglyph";
                    return "punc.fullwidth_punctuation";
                case "cap":
                    if (subtype == "CasingInconsistency") return "cap.casing_consistency";
                    if (subtype == "CrossRefCapitalization") return "cap.crossref_capitalization";
                    if (subtype == "AbstractAcronymIndependence") return "cap.abstract_acronym_independence";
                    return "cap.acronym_definition";
                case "dash":
                    if (subtype == "CJKLatinSpacing") return "dash.cjk_latin_spacing";
                    if (subtype == "LatinCJKSpacing") return "dash.latin_cjk_spacing";
                    return "dash.academic_hyphen_endash";
                case "data":
                    if (subtype == "ValueUnitSpacing") return "data.value_unit_spacing";
                    if (subtype == "ScientificNotation") return "data.scientific_notation";
                    if (subtype == "RangeExpression") return "data.from_range_expression";
                    if (subtype == "RangeEnDash") return "data.range_endash";
                    if (subtype == "PlusMinusSign") return "data.plus_minus_sign";
                    if (subtype == "StatisticalPValue") return "data.statistical_p_value";
                    if (subtype == "PlusMinusPrecision") return "data.plus_minus_precision";
                    if (subtype == "PercentRangeConsistency") return "data.percent_range_consistency";
                    if (subtype == "ThousandSeparatorConsistency") return "data.thousand_separator_consistency";
                    return "data.negative_minus_sign";
                case "ital":
                    if (subtype == "LatinUpright") return "ital.latin_phrase_upright";
                    if (subtype == "MathFunctionUpright") return "ital.math_function_upright";
                    if (subtype == "ExistingItalicReview") return "ital.existing_italics_review";
                    return "ital.variable_italic";
                case "sub":
                    if (subtype == "UnicodeSubscript") return "sub.unicode_subsup_to_native";
                    if (subtype == "ChemicalSubscriptMissing") return "sub.element_formula_subscript";
                    if (subtype == "DescriptiveSubscript") return "sub.descriptive_subscript";
                    return "sub.latex_inline_subsup";
                case "word":
                    if (subtype == "DataPluralAgreement") return "word.data_plural_agreement";
                    if (subtype == "RedundantInOrderTo") return "word.redundant_in_order_to";
                    if (subtype == "RedundantAsIsShown") return "word.redundant_as_is_shown";
                    return "word.chinglish_companion_syntax";
                default:
                    return moduleType + "." + subtype;
            }
        }
    }
}

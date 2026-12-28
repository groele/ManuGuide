using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ProfileMap = System.Collections.Generic.Dictionary<string, System.Collections.Generic.Dictionary<string, object>>;

namespace Manuscript_guide.Services
{
    public sealed class JournalRule
    {
        public string Id { get; set; } = Guid.NewGuid().ToString("N");
        public string Category { get; set; } = "";
        public string Source { get; set; } = "";
        public string Replacement { get; set; } = "";
        public string Note { get; set; } = "";
        public bool Enabled { get; set; } = true;
        public bool MatchCase { get; set; } = true;
        public bool WholeWord { get; set; }
        public bool AllowFix { get; set; }
        public bool? Italic { get; set; }
        internal int ScriptLine { get; set; }
        internal JournalRule Copy() => (JournalRule)MemberwiseClone();
    }

    public sealed class JournalStandard
    {
        public string Id { get; set; } = Guid.NewGuid().ToString("N");
        public string Name { get; set; } = "";
        public List<JournalRule> Rules { get; set; } = new List<JournalRule>();
        public ProfileMap Formats { get; set; } = new ProfileMap(StringComparer.OrdinalIgnoreCase);
        public string RuleScript { get; set; } = "";
        public bool ScriptEnabled { get; set; }
        public bool ScriptAllowFix { get; set; }

        // User-maintained notes travel with a standard, never with manuscript findings.
        // All values are inert, including URLs. Scan identity depends on the rules alone.
        internal string GuidelineSource { get; set; } = "";
        internal string GuidelineRevision { get; set; } = "";
        internal string ReviewedOn { get; set; } = "";
        internal bool HasProvenance => GuidelineSource != "" || GuidelineRevision != "" || ReviewedOn != "";

        internal bool SameProvenance(JournalStandard other) => other != null &&
            GuidelineSource == other.GuidelineSource && GuidelineRevision == other.GuidelineRevision &&
            ReviewedOn == other.ReviewedOn;

        // The source is the only authoritative representation. Generated rows
        // never become editable records or leak into the exchange format.
        private sealed class Program
        {
            internal readonly string Source;
            internal readonly bool AllowFix;
            internal readonly List<JournalRule> Generated;
            internal readonly SubmissionPolicy Policy;
            internal Program(string source, bool allowFix)
            {
                Source = source;
                AllowFix = allowFix;
                Generated = JournalScriptCompiler.CompilePlan(source, allowFix, out Policy);
                if (Generated.Count == 0 && Policy.Entries.Count == 0) throw new InvalidDataException("请至少写一条规则或投稿要求，再启用脚本。");
            }
        }

        private readonly object gate = new object();
        private volatile Program program;
        private JournalStandard view;

        internal JournalStandard Copy() => new JournalStandard
        {
            Id = Id, Name = Name, Rules = Rules?.Select(x => x?.Copy()).ToList(),
            Formats = Formats == null ? null : FormattingProfiles.Copy(Formats),
            RuleScript = RuleScript, ScriptEnabled = ScriptEnabled, ScriptAllowFix = ScriptAllowFix,
            GuidelineSource = GuidelineSource, GuidelineRevision = GuidelineRevision, ReviewedOn = ReviewedOn,
            program = this.program
        };

        // Import and revision recovery never inherit permission to change a manuscript.
        // Apply this only to detached objects, never the user's existing local settings.
        internal void ClearRepairPermissions()
        {
            ScriptAllowFix = false;
            foreach (var rule in Rules) rule.AllowFix = false;
        }

        internal SubmissionPolicy PolicyForSubmission()
        {
            if (!ScriptEnabled) return new SubmissionPolicy();
            lock (gate)
            {
                ForScan();
                return program.Policy;
            }
        }

        internal JournalStandard ForScan()
        {
            if (!ScriptEnabled) return this;
            lock (gate)
            {
                if (program == null || program.Source != RuleScript || program.AllowFix != ScriptAllowFix)
                {
                    program = new Program(RuleScript, ScriptAllowFix);
                    view = null;
                }
                int count = Rules.Count + program.Generated.Count;
                if (count > JournalStandards.RuleLimit)
                    throw new InvalidDataException($"手工规则与脚本共 {count} 条，最多 {JournalStandards.RuleLimit} 条。");
                // Retain the conflict graph across probes. A manual rule can
                // be replaced, removed or reordered during an editor session.
                bool reuse = view != null && view.Id == Id && view.Name == Name && view.Rules.Count == count;
                for (int i = 0; reuse && i < Rules.Count; ++i)
                    reuse = ReferenceEquals(view.Rules[i], Rules[i]);
                if (reuse) return view;
                var rows = new List<JournalRule>(count);
                rows.AddRange(Rules);
                foreach (var rule in program.Generated) rows.Add(rule.Copy());
                return view = new JournalStandard { Id = Id, Name = Name, Rules = rows, Formats = Formats };
            }
        }
    }

    internal static partial class JournalStandards
    {
        private static readonly UTF8Encoding StrictUtf8 = new UTF8Encoding(false, true);

        internal const int RuleLimit = 500;

        internal static JournalStandard Effective(JournalStandard journal) => journal?.ForScan();
        internal static List<JournalStandard> Copy(List<JournalStandard> values) =>
            values?.Select(x => x?.Copy()).ToList();

        private static void Text(string value, int length, string label, bool required = true)
        {
            if (value == null || (required && string.IsNullOrWhiteSpace(value)) ||
                value.Length > length || value.Any(c => char.IsControl(c) || c == '\u2028' || c == '\u2029'))
                throw new InvalidDataException($"{label}应为{(required ? "非空" : "")}单行文本，最多 {length} 个字符。");
            try { StrictUtf8.GetByteCount(value); }
            catch (EncoderFallbackException) { throw new InvalidDataException(label + "包含无效字符。"); }
        }

        private static void ProvenanceText(string value, int length, string label)
        {
            Text(value, length, label, false);
            if (value != value.Trim() || value.Any(c => char.GetUnicodeCategory(c) == UnicodeCategory.Format))
                throw new InvalidDataException(label + "不能含首尾空格或不可见格式字符。");
        }

        internal static void ValidateProvenance(JournalStandard value)
        {
            ProvenanceText(value.GuidelineSource, 512, "规范来源");
            ProvenanceText(value.GuidelineRevision, 60, "规范版本");
            if (value.ReviewedOn != "" && (value.ReviewedOn?.Length != 10 ||
                !DateTime.TryParseExact(value.ReviewedOn, "yyyy-MM-dd", CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out _)))
                throw new InvalidDataException("请输入有效的维护日期，如 2026-03-15，或留空。");
        }

        private static void VerifyId(string id)
        {
            if (!Guid.TryParseExact(id, "N", out var value) || value == Guid.Empty || id.Length != 32)
                throw new InvalidDataException("期刊或规则标识无效。");
        }

        internal static void ValidateRule(JournalRule rule)
        {
            Text(rule.Category, 40, "规则类型");
            if (rule.Category != rule.Category.Trim()) throw new InvalidDataException("规则类型两端不能有空格。");
            Text(rule.Source, 128, "原写法");
            Text(rule.Replacement, 256, "推荐写法", rule.AllowFix && !rule.Italic.HasValue);
            Text(rule.Note, 200, "说明", false);
            if (rule.Replacement.Length != 0 && string.IsNullOrWhiteSpace(rule.Replacement))
                throw new InvalidDataException("推荐写法不能全为空格。仅保留原文时请留空。");
            foreach (var text in new[] { rule.Source, rule.Replacement })
                if (text.Any(c => char.IsSurrogate(c) || char.GetUnicodeCategory(c) == System.Globalization.UnicodeCategory.Format))
                    throw new InvalidDataException("Word 校对暂不支持包含零宽格式字符或辅助平面字符的写法，请使用普通文本。");
            if (rule.AllowFix && !rule.Italic.HasValue && rule.Source == rule.Replacement && rule.MatchCase)
                throw new InvalidDataException("允许替换时，推荐写法应与原写法不同。");
        }

        internal static void Validate(JournalStandard value, bool checkFonts)
        {
            if (value?.Rules == null || value.Formats == null)
                throw new InvalidDataException("期刊缺少规则或排版方案列表。");
            VerifyId(value.Id);
            ValidateProvenance(value);
            Text(value.Name, 60, "期刊名");
            if (value.Name != value.Name.Trim()) throw new InvalidDataException("期刊名两端不能有空格。");
            if (value.Rules.Count > RuleLimit || value.Formats.Count > 50)
                throw new InvalidDataException("每个期刊最多保存 500 条规则和 50 套版式。");
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var rule in value.Rules)
            {
                if (rule == null) throw new InvalidDataException("期刊规则不能为空。");
                VerifyId(rule.Id);
                if (!ids.Add(rule.Id)) throw new InvalidDataException("期刊中的规则标识重复。");
                ValidateRule(rule);
            }
            JournalScriptFile.ValidateSource(value.RuleScript);
            if (!value.ScriptEnabled && value.ScriptAllowFix)
                throw new InvalidDataException("未启用脚本时不能授权替换。");
            if (value.ScriptEnabled) Effective(value);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string name in value.Formats.Keys)
            {
                if (FormattingProfiles.Name(name) != name || !names.Add(name))
                    throw new InvalidDataException("版式名称有多余空格或同名冲突。");
                FormattingProfiles.Read(value.Formats, name, checkFonts);
            }
        }

    }
}

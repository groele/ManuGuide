using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Services
{
    // Limits live in the journal source. They never create text matches or confer correction permission.
    internal sealed partial class SubmissionPolicy
    {
        internal int AbstractWords { get; set; }
        internal int AbstractHan { get; set; }
        internal int BodyWords { get; set; }
        internal int BodyHan { get; set; }
        internal bool ExcludeMethods { get; private set; }
        internal bool IncludeCaptions { get; private set; }
        internal bool HasBodyScope => ExcludeMethods || IncludeCaptions;
        internal bool MeasureBody => BodyWords > 0 || BodyHan > 0 || HasBodyScope;
        internal int KeywordsMin { get; set; }
        internal int KeywordsMax { get; set; }
        internal bool RequireData { get; set; }
        internal bool RequireInterests { get; set; }
        internal bool RequireContributions { get; set; }
        internal bool RequireFunding { get; set; }

        // These are explicit inputs scoped to the chosen profile, never inferred
        // from filenames, document contents or another active Word window.
        private readonly Dictionary<string, string> factors = new Dictionary<string, string>(StringComparer.Ordinal);
        internal IReadOnlyDictionary<string, string> StudyFactors => factors;
        internal string ArticleType { get; private set; }
        internal bool HasStudy => ArticleType != null || factors.Count > 0;
        internal string StudyInputs => (ArticleType ?? "") + "|" +
            string.Join("|", factors.OrderBy(f => f.Key, StringComparer.Ordinal).Select(f => f.Key + "=" + f.Value));
        internal bool NeedsSubmission37 => HasStudy || FileRules.Count > 0;

        internal static readonly IReadOnlyDictionary<string, string> Articles =
            new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(new Dictionary<string, string>
            {
                ["research"] = "研究论文", ["review"] = "综述", ["case_report"] = "病例报告",
                ["clinical_trial"] = "临床试验", ["other"] = "其他"
            });
        internal static readonly IReadOnlyDictionary<string, string> StudyLabels =
            new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(new Dictionary<string, string>
            {
                ["humans"] = "人体研究", ["animals"] = "动物研究", ["clinical"] = "试验注册",
                ["data"] = "数据可用性", ["publication"] = "发表同意"
            });
        internal static readonly IReadOnlyDictionary<string, string> Applicability =
            new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(new Dictionary<string, string>
            {
                ["unknown"] = "待确认", ["yes"] = "适用", ["no"] = "不适用"
            });

        internal void AddArticle(string value, int line)
        {
            if (ArticleType != null || !Articles.TryGetValue(value, out string name))
                throw new InvalidDataException("文章类型限设一次，支持 research、review、case_report、clinical_trial、other。");
            ArticleType = value;
            entries.Add(new Entry { Key = "article", Line = line, Label = "文章类型 · " + name,
                Statement = "article " + value });
        }

        internal void AddStudy(string key, string value, int line)
        {
            if (!StudyLabels.TryGetValue(key, out string label) || !Applicability.TryGetValue(value, out string choice))
                throw new InvalidDataException("研究条件支持 humans、animals、clinical、data、publication，取值为 yes、no 或 unknown。");
            if (factors.ContainsKey(key)) throw new InvalidDataException("同一研究条件不能重复设置。");
            factors.Add(key, value);
            entries.Add(new Entry { Key = "study-" + key, Line = line, Label = label + " · " + choice,
                Statement = "study " + key + " " + value });
        }

        // Snapshot only the canonical inputs read by each evaluator. Never retain a
        // mutable policy or derive a cache key from a translated caption.
        internal string SummaryInputs => string.Join(":", new[] {
            AbstractWords, AbstractHan, KeywordsMin, KeywordsMax, RequireData ? 1 : 0,
            RequireInterests ? 1 : 0, RequireContributions ? 1 : 0, RequireFunding ? 1 : 0,
            ConfiguredOnly ? 1 : 0
        }.Select(n => n.ToString(CultureInfo.InvariantCulture)));

        private string SectionDefinitions => string.Join("\n", entries
            .Where(e => e.Key.StartsWith("section-", StringComparison.Ordinal)).Select(e => e.Statement));
        internal string SectionInputs => (OrderedSections ? "1:" : "0:") + SectionDefinitions;
        internal string LengthInputs => BodyWords.ToString(CultureInfo.InvariantCulture) + ":" +
            BodyHan.ToString(CultureInfo.InvariantCulture) + ":" +
            (ExcludeMethods ? "1:" : "0:") + (IncludeCaptions ? "1:" : "0:") + SectionDefinitions;

        internal sealed class Entry
        {
            internal int Line;
            internal bool Profile;
            internal string Label, Key, Statement, BlindLabel;
        }

        private readonly List<Entry> entries = new List<Entry>();
        internal IReadOnlyList<Entry> Entries => entries;

        internal void Add(string directive, string key, string argument, int line)
        {
            if (entries.Exists(item => item.Key == key)) throw new InvalidDataException("同一期刊要求不能重复设置。");
            string label, statement = directive + " " + key;
            if (directive == "limit")
            {
                bool body = key == "body_words" || key == "body_han";
                int max = body ? 500000 : key == "keywords_min" || key == "keywords_max" ? 100 : 10000;
                if (argument == null || argument.Length > (body ? 6 : 5) ||
                    !int.TryParse(argument, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ||
                    value <= 0 || value > max)
                    throw new InvalidDataException($"限额应为 1 至 {max} 的整数，未设限请删除该行。");
                statement += " " + value.ToString(CultureInfo.InvariantCulture);
                switch (key)
                {
                    case "body_words": BodyWords = value; label = $"英文正文 ≤ {value} 词"; break;
                    case "body_han": BodyHan = value; label = $"中文正文 ≤ {value} 个汉字"; break;
                    case "abstract_words": AbstractWords = value; label = $"英文摘要 ≤ {value} 词"; break;
                    case "abstract_han": AbstractHan = value; label = $"中文摘要 ≤ {value} 个汉字"; break;
                    case "keywords_min": KeywordsMin = value; label = $"关键词 ≥ {value} 个"; break;
                    case "keywords_max": KeywordsMax = value; label = $"关键词 ≤ {value} 个"; break;
                    default: throw new InvalidDataException("限额支持 abstract_words、abstract_han、body_words、body_han、keywords_min、keywords_max。");
                }
                if (KeywordsMax > 0 && KeywordsMin > KeywordsMax)
                    throw new InvalidDataException("关键词最少数量不能大于最多数量。");
            }
            else if (directive == "scope")
            {
                switch (key)
                {
                    case "exclude_methods": ExcludeMethods = true; label = "正文不计独立方法章节"; break;
                    case "include_captions": IncludeCaptions = true; label = "正文计入独立图注和表注"; break;
                    default: throw new InvalidDataException("篇幅口径支持 exclude_methods、include_captions。");
                }
            }
            else
            {
                switch (key)
                {
                    case "data": RequireData = true; label = "数据可用性"; break;
                    case "interests": RequireInterests = true; label = "利益冲突"; break;
                    case "contributions": RequireContributions = true; label = "作者贡献"; break;
                    case "funding": RequireFunding = true; label = "资助信息"; break;
                    default: throw new InvalidDataException("声明支持 data、interests、contributions、funding。");
                }
                label = "需核对 · " + label;
            }
            entries.Add(new Entry { Line = line, Label = label, Key = key, Statement = statement });
        }

        private static int FindComment(string line)
        {
            bool quoted = false;
            for (int i = 0; i < line.Length; i++)
            {
                if (quoted && line[i] == '\\') { i++; continue; }
                if (line[i] == '"') quoted = !quoted;
                if (!quoted && line[i] == '#') return i;
            }
            return -1;
        }

        // Each editor owns only its directives. Keep other lines, inline comments
        // (even after quoted '#' characters) and nonstandard spacing untouched.
        internal string Rewrite(string source, SubmissionPolicy next, bool profile = false)
        {
            var existing = entries.Where(e => e.Profile == profile).ToDictionary(item => item.Line);
            var replacement = next.entries.Where(e => e.Profile == profile).ToDictionary(item => item.Key);
            var output = new StringBuilder();
            int start = 0, line = 0;
            while (start < source.Length)
            {
                int end = start;
                while (end < source.Length && source[end] != '\r' && source[end] != '\n') ++end;
                string value = source.Substring(start, end - start);
                int after = end;
                if (after < source.Length && source[after] == '\r') ++after;
                if (after < source.Length && source[after] == '\n') ++after;
                if (!existing.TryGetValue(++line, out var old)) output.Append(source, start, after - start);
                else
                {
                    int hash = FindComment(value);
                    bool keep = replacement.TryGetValue(old.Key, out var update);
                    if (keep && update.Statement == old.Statement)
                        output.Append(source, start, after - start);
                    else if (keep || hash >= 0)
                    {
                        int indent = value.Length - value.TrimStart(' ', '\t').Length;
                        output.Append(value, 0, indent);
                        if (keep) output.Append(update.Statement);
                        if (hash >= 0) output.Append(keep ? " " : "").Append(value.Substring(hash));
                        output.Append(source, end, after - end);
                    }
                    replacement.Remove(old.Key);
                }
                start = after;
            }
            foreach (var item in next.entries.Where(e => e.Profile == profile && replacement.ContainsKey(e.Key)))
            {
                if (output.Length > 0 && output[output.Length - 1] != '\r' && output[output.Length - 1] != '\n')
                    output.Append("\r\n");
                output.Append(item.Statement);
            }
            string edited = output.ToString();
            JournalScriptFile.ValidateSource(edited);
            JournalScriptCompiler.Compile(edited, false);
            return edited;
        }
    }
}

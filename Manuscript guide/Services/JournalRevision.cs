using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    // Preview only detached copies. The settings snapshot is untouched until explicit acceptance.
    internal sealed class JournalRevision
    {
        internal JournalStandard Candidate { get; }
        internal JournalPreflight Preflight { get; }
        internal string Summary { get; }
        internal string Details { get; }
        internal string Review { get; }
        internal int Added { get; private set; }
        internal int Changed { get; private set; }
        internal int Removed { get; private set; }
        internal int Conflicts { get; }
        private readonly List<string> lines = new List<string>();

        internal JournalRevision(PluginSettings settings, JournalStandard current, JournalStandard source)
        {
            if (settings.JournalStandards.Count >= 100)
                throw new InvalidOperationException("已达到 100 个期刊的上限，无法再添加副本。");
            var detached = new PluginSettings { JournalStandards = new List<JournalStandard>(settings.JournalStandards) };
            Candidate = JournalStandards.ImportCopy(detached, source);
            var before = current ?? new JournalStandard();
            var prior = before.ForScan().Rules;
            var next = Candidate.ForScan().Rules;
            var policy = Candidate.PolicyForSubmission().Entries;
            // Ask the scanner to identify potential conflicts even though write permission
            // has been cleared. This is a hypothetical preview on fresh, isolated rule objects.
            var hypothetical = next.Select(rule =>
            {
                var copy = rule.Copy();
                copy.AllowFix = copy.Italic.HasValue || copy.Replacement.Length > 0;
                return copy;
            }).ToList();
            var blocked = JournalScanner.PreviewConflicts(hypothetical);
            var conflicts = hypothetical.Where(r => blocked(r.Id)).ToList();
            Conflicts = conflicts.Count;
            CompareProvenance(before, Candidate);
            if (Conflicts > 0)
            {
                lines.Add("可能冲突的规则 · 请核对同一原词的目标、正斜体或循环替换");
                lines.AddRange(conflicts.Select(r => "• " + RuleDescription(r)));
                lines.Add("");
            }
            CompareRules(prior, next);
            var oldFormats = FormatRows(before);
            var newFormats = FormatRows(Candidate);
            CompareNamed("版式", oldFormats, newFormats);
            CompareNamed("投稿要求", PolicyRows(before), PolicyRows(Candidate));
            if (before.ScriptEnabled != Candidate.ScriptEnabled || before.RuleScript != Candidate.RuleScript ||
                before.ScriptAllowFix != Candidate.ScriptAllowFix)
            {
                AddChange("脚本", ScriptState(before), ScriptState(Candidate));
                if (before.RuleScript != Candidate.RuleScript) lines.Add("脚本源文有变化，可在脚本页逐行核对。");
            }
            if (Added + Changed + Removed + Conflicts == 0) lines.Add("规则、版式、脚本与投稿要求均无差异。");
            Preflight = JournalPreflight.Inspect(Candidate);
            bool sameVersion = current != null && Candidate.GuidelineSource.Length > 0 &&
                Candidate.GuidelineRevision.Length > 0 && current.GuidelineSource == Candidate.GuidelineSource &&
                current.GuidelineRevision == Candidate.GuidelineRevision;
            bool changedContent = sameVersion && (!SameChecks(prior, next) ||
                !SameFormats(oldFormats, newFormats) || before.ScriptEnabled != Candidate.ScriptEnabled ||
                before.RuleScript != Candidate.RuleScript);
            const string mismatch = "来源和版本相同，但规则、脚本或版式不同。请向维护者核实后再选用。";
            Details = (changedContent ? mismatch + Environment.NewLine + Environment.NewLine : "") +
                Preflight.Details + Environment.NewLine + Environment.NewLine + string.Join(Environment.NewLine, lines);
            Review = ReviewText(current, changedContent ? mismatch : "");
            Summary = $"手工 {Candidate.Rules.Count} 条 · 脚本生成 {next.Count - Candidate.Rules.Count} 条 · " +
                $"版式 {Candidate.Formats.Count} 套 · 投稿要求 {policy.Count} 项\n" +
                $"新增 {Added} · 修改 {Changed} · 仅原方案有 {Removed} · 可能冲突 {Conflicts} 条";
        }

        // Compare author-controlled content only. Imported IDs and repair grants change
        // during isolation and must not trigger a same-version warning by themselves.
        private static bool SameChecks(List<JournalRule> before, List<JournalRule> after) =>
            before.Count == after.Count && before.Zip(after, (a, b) =>
                a.Source == b.Source && a.Replacement == b.Replacement && a.Category == b.Category &&
                a.Note == b.Note && a.WholeWord == b.WholeWord && a.MatchCase == b.MatchCase &&
                a.Italic == b.Italic && a.Enabled == b.Enabled).All(same => same);

        private static bool SameFormats(Dictionary<string, string> before, Dictionary<string, string> after) =>
            before.Count == after.Count && before.All(pair =>
                after.TryGetValue(pair.Key, out var other) && other == pair.Value);

        // Designed for sharing. Never append the local difference text, custom names,
        // URLs, script source or an arbitrary version string to this summary.
        private string ReviewText(JournalStandard current, string mismatch)
        {
            string State(string old, string incoming)
            {
                if (incoming.Length == 0) return "未填写";
                if (string.IsNullOrEmpty(old)) return "已记录";
                return old == incoming ? "与当前相同" : "与当前不同";
            }
            string Date(string value) => DateTime.TryParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out var recorded) ? recorded.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "未填写";
            var rows = new List<string>
            {
                "团队复核 · " + (current == null ? "未指定对照方案" : "已与保存的方案对照"),
                "来源" + State(current?.GuidelineSource, Candidate.GuidelineSource) +
                    "　版本" + State(current?.GuidelineRevision, Candidate.GuidelineRevision),
                "维护日期　" + (current == null ? "" : Date(current.ReviewedOn) + " → ") + Date(Candidate.ReviewedOn)
            };
            if (mismatch.Length > 0) rows.Add(mismatch);
            if (Candidate.ReviewedOn.Length > 0 && current != null &&
                string.CompareOrdinal(Candidate.ReviewedOn, current.ReviewedOn) < 0)
                rows.Add("副本维护日期早于当前方案，请核对版本。");
            if (Candidate.GuidelineSource.Length == 0 || Candidate.GuidelineRevision.Length == 0 ||
                Candidate.ReviewedOn.Length == 0)
                rows.Add("共享前请在期刊资料补全来源、版本和维护日期。");
            rows.Add("资料由维护者填写，未联网核实。来源和版本原文请在本机差异页查看。");
            rows.Add("");
            rows.Add(Preflight.Summary);
            rows.Add($"启用规则 {Preflight.ActiveRules} 条 · 投稿要求 {Preflight.Requirements} 项 · 版式 {Candidate.Formats.Count} 套");
            if (current != null) rows.Add($"新增 {Added} · 修改 {Changed} · 仅当前方案有 {Removed}");
            rows.Add($"重复建议 {Preflight.DuplicateCount} 条 · 潜在冲突 {Conflicts} 条");
            rows.Add("导入或恢复只添加未启用的副本，修复权限需要另行授权。");
            return string.Join(Environment.NewLine, rows);
        }

        private void CompareProvenance(JournalStandard before, JournalStandard next)
        {
            if (!before.HasProvenance && !next.HasProvenance) return;
            lines.Add("来源与版本 · 由维护者填写，未联网核实");
            if (before.ReviewedOn.Length > 0 && next.ReviewedOn.Length > 0 &&
                string.CompareOrdinal(next.ReviewedOn, before.ReviewedOn) < 0)
                lines.Add("副本的维护日期早于原方案，请确认适用的投稿要求。");
            void CompareField(string label, string oldValue, string newValue)
            {
                if (oldValue != newValue)
                    AddChange(label, oldValue.Length == 0 ? null : oldValue, newValue.Length == 0 ? null : newValue);
                else if (newValue.Length != 0) lines.Add(label + "　" + newValue);
            }
            CompareField("规范来源", before.GuidelineSource, next.GuidelineSource);
            CompareField("规范版本", before.GuidelineRevision, next.GuidelineRevision);
            CompareField("维护日期", before.ReviewedOn, next.ReviewedOn);
            lines.Add("");
        }

        private static string ScriptState(JournalStandard value) => value.RuleScript.Length == 0 ? null :
            (value.ScriptEnabled ? value.ScriptAllowFix ? "启用，允许修复" : "启用，仅提示" : "已停用的草稿") +
            $" · {value.RuleScript.Length} 字符";

        private static string RuleDescription(JournalRule r) =>
            (r.ScriptLine > 0 ? "脚本" : "手工") + " · " + r.Category + " · “" + r.Source + "”" +
            (r.Replacement.Length == 0 ? " 保留原文" : " → “" + r.Replacement + "”") +
            (r.Italic.HasValue ? r.Italic.Value ? " · 斜体" : " · 正体" : "") +
            (r.MatchCase ? " · 区分大小写" : " · 忽略大小写") + (r.WholeWord ? " · 整词" : " · 部分") +
            (r.Enabled ? "" : " · 停用") + (r.AllowFix ? " · 已授权" : "") +
            (r.Note.Length == 0 ? "" : " · " + r.Note);

        private void AddChange(string name, string old, string next)
        {
            if (old == null) { Added++; lines.Add("＋ 新增" + name + "　" + next); }
            else if (next == null) { Removed++; lines.Add("－ 仅原方案有" + name + "　" + old); }
            else { Changed++; lines.Add("● 修改" + name + "　" + old + "\n    → " + next); }
        }

        private void CompareRules(List<JournalRule> old, List<JournalRule> next)
        {
            // IDs are regenerated on import. Match a multiset rather than overwriting
            // repeated source phrases, and pair exact matches before displaying changes.
            var left = old.ToList();
            var right = new List<JournalRule>();
            foreach (var row in next)
            {
                int i = left.FindIndex(r => r.Source == row.Source && r.Category == row.Category &&
                    r.Replacement == row.Replacement && r.Note == row.Note && r.Enabled == row.Enabled &&
                    r.MatchCase == row.MatchCase && r.WholeWord == row.WholeWord && r.Italic == row.Italic &&
                    r.AllowFix == row.AllowFix && (r.ScriptLine > 0) == (row.ScriptLine > 0));
                if (i >= 0) left.RemoveAt(i);
                else right.Add(row);
            }
            foreach (var row in right)
            {
                int i = left.FindIndex(r => r.Source == row.Source && (r.ScriptLine > 0) == (row.ScriptLine > 0));
                AddChange("规则", i >= 0 ? RuleDescription(left[i]) : null, RuleDescription(row));
                if (i >= 0) left.RemoveAt(i);
            }
            foreach (var row in left) AddChange("规则", RuleDescription(row), null);
            if (left.Count == 0 && right.Count == 0 &&
                !old.Select(RuleDescription).SequenceEqual(next.Select(RuleDescription)))
                AddChange("规则顺序", "原顺序", "排列已调整");
        }

        private static Dictionary<string, string> PolicyRows(JournalStandard value) =>
            value.PolicyForSubmission().Entries.ToDictionary(e => e.Key, e => e.Label + " · " + e.Statement);

        private static readonly Dictionary<string, string> Labels = new Dictionary<string, string>
        {
            ["LatinFont"] = "西文字体", ["EastAsianFont"] = "中文字体", ["FontSize"] = "字号",
            ["LineSpacing"] = "行距", ["SpaceBefore"] = "段前", ["SpaceAfter"] = "段后",
            ["FirstLineChars"] = "首行缩进", ["Alignment"] = "对齐", ["KeepWithNext"] = "与下段同页",
            ["KeepTogether"] = "段中不分页", ["WidowControl"] = "孤行控制"
        };

        private static Dictionary<string, string> FormatRows(JournalStandard value)
        {
            string Describe(KeyValuePair<string, object> item)
            {
                string text = item.Value is bool b ? b ? "开" : "关" :
                    item.Key == "Alignment" && item.Value is int n && n >= 0 && n < 4
                    ? new[] { "左", "居中", "右", "两端" }[n] :
                    Convert.ToString(item.Value, CultureInfo.InvariantCulture);
                return (Labels.TryGetValue(item.Key, out string caption) ? caption : item.Key) + " " + text;
            }
            return value.Formats.ToDictionary(f => f.Key, f => f.Key + " · " +
                string.Join("、", f.Value.OrderBy(k => k.Key, StringComparer.Ordinal).Select(Describe)),
                StringComparer.OrdinalIgnoreCase);
        }

        private void CompareNamed(string group, Dictionary<string, string> old, Dictionary<string, string> next)
        {
            foreach (string key in old.Keys.Union(next.Keys, old.Comparer))
            {
                old.TryGetValue(key, out var a);
                next.TryGetValue(key, out var b);
                if (a != b) AddChange(group, a, b);
            }
        }
    }

    // Snapshots are portable journal files, never a second settings database.
    // The original journal ID partitions history, even after a rename.
    internal sealed class JournalRevisionHistory
    {
        private const string Stamp = "yyyyMMdd-HHmmss-fff";
        private readonly string id;
        internal string Folder { get; }

        internal sealed class Record
        {
            internal string FileName { get; }
            private readonly DateTime saved;
            internal Record(string fileName, DateTime utc)
            {
                FileName = fileName;
                saved = DateTime.SpecifyKind(utc, DateTimeKind.Utc).ToLocalTime();
            }
            public override string ToString() => saved.ToString("yyyy-MM-dd  HH:mm:ss.fff", CultureInfo.InvariantCulture);
        }

        internal JournalRevisionHistory(string journalId, string root = null)
        {
            if (!Guid.TryParseExact(journalId, "N", out var key) || key == Guid.Empty || journalId.Length != 32)
                throw new InvalidDataException("期刊编号无效。");
            id = key.ToString("N");
            if (root == null)
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (string.IsNullOrWhiteSpace(local)) throw new IOException("无法获取本机应用数据目录。");
                root = Path.Combine(local, "ManuscriptGuide", "JournalVersions");
            }
            Folder = Path.Combine(root, id);
        }

        internal List<Record> List()
        {
            var result = new List<Record>();
            if (!Directory.Exists(Folder)) return result;
            foreach (string path in Directory.EnumerateFiles(Folder, "*.json"))
            {
                var name = Path.GetFileNameWithoutExtension(path);
                if (name.Length != Stamp.Length + 33 || name[Stamp.Length] != '-' ||
                    !Guid.TryParseExact(name.Substring(Stamp.Length + 1), "N", out _) ||
                    !DateTime.TryParseExact(name.Substring(0, Stamp.Length), Stamp, CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out DateTime time)) continue;
                result.Add(new Record(Path.GetFileName(path), time));
            }
            return result.OrderByDescending(item => item.FileName, StringComparer.Ordinal).ToList();
        }

        internal string Save(JournalStandard journal)
        {
            Check(journal);
            var snapshot = journal.Copy();
            snapshot.ClearRepairPermissions();
            string name = DateTime.UtcNow.ToString(Stamp, CultureInfo.InvariantCulture) + "-" +
                Guid.NewGuid().ToString("N") + ".json";
            JournalFile.Write(Path.Combine(Folder, name), snapshot);
            return name;
        }

        internal JournalStandard Read(Record record)
        {
            if (record == null || Path.GetFileName(record.FileName) != record.FileName)
                throw new InvalidDataException("请选择一个本机版本。");
            var result = JournalFile.Read(Path.Combine(Folder, record.FileName));
            Check(result);
            result.ClearRepairPermissions();
            return result;
        }

        private void Check(JournalStandard value)
        {
            if (!string.Equals(value?.Id, id, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("版本与期刊编号不符，未改动当前方案。");
        }
    }
}

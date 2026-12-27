using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal enum SubmissionLevel { Info, Review, Attention, Unknown }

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

    // Deliberately keep Word objects, field codes and the full text out of the report.
    internal sealed class SubmissionReport
    {
        internal sealed class Group
        {
            internal SubmissionProvider Provider { get; }
            internal string Name => Provider.Name;
            internal IReadOnlyList<SubmissionCheck> Rows { get; }
            internal bool Complete { get; }
            internal string State { get; }

            internal string Inputs { get; }

            internal Group(SubmissionProvider provider, IEnumerable<SubmissionCheck> rows, string inputs = null)
            {
                Provider = provider;
                Inputs = inputs;
                var items = rows.ToList();
                Dictionary<string, int> occurrences = null;
                for (int i = 0; i < items.Count; i++)
                {
                    var row = items[i];
                    if (row.RuleId != null) continue;
                    string rule = provider.Source == SubmissionSource.Word ? SubmissionCheck.HostRule(row.Title) : null;
                    rule = rule ?? provider.Id + ".other";
                    if (occurrences == null) occurrences = new Dictionary<string, int>(StringComparer.Ordinal);
                    occurrences.TryGetValue(rule, out int count);
                    occurrences[rule] = ++count;
                    items[i] = row.WithRule(rule, count);
                }
                Rows = items.AsReadOnly();
                int unknown = Rows.Count(r => r.Level == SubmissionLevel.Unknown);
                Complete = unknown == 0 && Rows.Count > 0;
                State = provider.Source == SubmissionSource.Manual ? "人工核对" :
                    Complete ? "已检查" : unknown == Rows.Count ? "未核验" : "部分未核验";
            }

            internal bool CanReuse(SubmissionProvider provider) =>
                Complete && Provider.Source == SubmissionSource.VisibleText && Provider.Matches(provider);

            internal string ExportTitle(SubmissionCheck row, bool blind)
            {
                if (!blind) return row.Title;
                if (Provider.Disclosure == SubmissionDisclosure.SectionLabels)
                {
                    switch (row.RuleId)
                    {
                        case "section.required": return "必需章节 " + row.Instance.ToString(CultureInfo.InvariantCulture);
                        case "section.order": return "章节顺序";
                        case "section.scope": return "章节核验范围";
                        default: return "章节核验项";
                    }
                }
                return row.RuleId == null || row.RuleId == Provider.Id + ".other" ? "核验项目" : row.Title;
            }

            internal string ExportDetail(SubmissionCheck row, bool blind)
            {
                if (!blind) return row.Detail;
                if (Provider.Disclosure == SubmissionDisclosure.SectionLabels ||
                    row.RuleId == null || row.RuleId == Provider.Id + ".other")
                    return row.BlindDetail ?? "请在原稿中核对该项。";
                return row.BlindDetail ?? row.Detail;
            }
        }

        internal const string Scope = "主文档核验，不含单独上传的附件。声明和引文以可识别文字为准，请按目标期刊要求复核。";
        internal IReadOnlyList<Group> Groups { get; }
        internal string CoverageLabel { get; }
        internal string CoverageDetail { get; }
        internal DateTime Captured { get; }
        internal string Summary { get; }
        internal int Pending { get; }

        internal bool Blind { get; }
        internal string JournalLabel { get; }
        internal string Requirements { get; }
        internal int ReusedGroups { get; }
        private readonly string journalId, policyKey, exportRequirements;
        private readonly byte[] fingerprint;
        private readonly bool scriptEnabled;
        private readonly CitationMode citationMode;

        private SubmissionReport(DateTime captured, IEnumerable<Group> groups, byte[] signature,
            string identity, string journalName, SubmissionPolicy policy, bool blind, int reused, bool enabled)
        {
            Captured = captured;
            Blind = blind;
            journalId = identity;
            scriptEnabled = enabled;
            citationMode = policy.Citations;
            JournalLabel = journalName == null ? "通用核验" : journalName +
                (policy.Entries.Count == 0 ? " · 未设投稿要求" : $" · {policy.Entries.Count} 项要求");
            policyKey = policy.Signature;
            Requirements = string.Join("，", policy.Entries.Select(p => p.Label));
            exportRequirements = blind ? string.Join("，", policy.Entries.Select(p => p.BlindLabel ?? p.Label)) : Requirements;
            fingerprint = signature;
            ReusedGroups = reused;
            Groups = groups.ToList().AsReadOnly();
            var missing = SubmissionProviders.Catalog.Where(p => p.InactiveReason != null &&
                !p.Enabled(policy, blind)).ToList();
            int incomplete = Groups.Count(g => !g.Complete);
            CoverageLabel = $"检查范围 · {Groups.Count} 组" + (incomplete == 0 ? "" : $" · {incomplete} 组需复核");
            CoverageDetail = string.Join("\n", Groups.Select(g => g.Name + " · " + g.State)
                .Concat(missing.Select(p => p.Name + " · " + p.InactiveReason)));
            var rows = Groups.SelectMany(g => g.Rows).ToList();
            Pending = rows.Count(r => r.Level != SubmissionLevel.Info);
            Summary = Counts(rows);
        }

        // Hash the exact Word UTF-16 code units. Encoding fallbacks can otherwise
        // collapse distinct unpaired surrogates. Bound scratch space on long papers.
        private static byte[] Signature(string text, CancellationToken token)
        {
            if (text == null) return null;
            int chunk = Math.Min(16384, text.Length);
            var units = new char[chunk];
            var buffer = new byte[chunk * sizeof(char)];
            using (var hash = SHA256.Create())
            {
                for (int start = 0; start < text.Length;)
                {
                    token.ThrowIfCancellationRequested();
                    int count = Math.Min(chunk, text.Length - start);
                    text.CopyTo(start, units, 0, count);
                    Buffer.BlockCopy(units, 0, buffer, 0, count * sizeof(char));
                    hash.TransformBlock(buffer, 0, count * sizeof(char), null, 0);
                    start += count;
                }
                hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                return hash.Hash;
            }
        }

        internal static string Counts(IReadOnlyList<SubmissionCheck> rows)
        {
            int urgent = rows.Count(r => r.Level == SubmissionLevel.Attention);
            int review = rows.Count(r => r.Level == SubmissionLevel.Review);
            int unknown = rows.Count(r => r.Level == SubmissionLevel.Unknown);
            return $"优先核对 {urgent}  ·  待确认 {review}  ·  未核验 {unknown}";
        }

        internal bool SameProfile(SubmissionReport previous) =>
            previous != null && previous.Blind == Blind && previous.journalId == journalId &&
            previous.scriptEnabled == scriptEnabled && previous.citationMode == citationMode &&
            previous.JournalLabel == JournalLabel && previous.policyKey == policyKey;

        internal bool SameSnapshot(SubmissionReport previous)
        {
            if (!SameProfile(previous) || Groups.Count != previous.Groups.Count ||
                (fingerprint == null) != (previous.fingerprint == null) ||
                (fingerprint != null && !fingerprint.SequenceEqual(previous.fingerprint))) return false;
            for (int i = 0; i < Groups.Count; ++i)
            {
                var a = Groups[i];
                var b = previous.Groups[i];
                if (ReferenceEquals(a, b)) continue;
                if (!a.Provider.Matches(b.Provider) || a.Rows.Count != b.Rows.Count) return false;
                for (int j = 0; j < a.Rows.Count; ++j)
                {
                    var left = a.Rows[j];
                    var right = b.Rows[j];
                    if (left.RuleId != right.RuleId || left.Instance != right.Instance || left.BlindDetail != right.BlindDetail ||
                        left.Level != right.Level || left.Title != right.Title || left.Detail != right.Detail ||
                        left.BlindTitle != right.BlindTitle || left.Target != right.Target) return false;
                }
            }
            return true;
        }

        // Compare check outcomes, never the user's text. Rows no longer present
        // cannot be presumed fixed: a section may simply have become unreadable.
        internal sealed class Comparison
        {
            internal readonly List<Group> Groups = new List<Group>();
            internal int Added, Updated, Missing;
            internal int Count => Added + Updated + Missing;
            internal string Summary => $"新增 {Added}  ·  更新 {Updated}  ·  未列出 {Missing}";
        }

        internal Comparison Compare(SubmissionReport previous)
        {
            if (!SameProfile(previous)) return null;
            var result = new Comparison();
            foreach (var current in Groups)
            {
                var old = previous.Groups.FirstOrDefault(g => g.Provider.Matches(current.Provider));
                if (ReferenceEquals(current, old)) continue;
                var remaining = old?.Rows.ToList() ?? new List<SubmissionCheck>();
                var changes = new List<SubmissionCheck>();
                var candidates = new List<SubmissionCheck>();
                // Untyped legacy host rows retain their multiset behaviour. All
                // declared rules compare by ID and instance, never by caption.
                bool SameRule(SubmissionCheck a, SubmissionCheck b) =>
                    a.RuleId == b.RuleId && (a.RuleId == current.Provider.Id + ".other"
                        ? a.Title == b.Title : a.Instance == b.Instance);
                foreach (var row in current.Rows)
                {
                    int same = remaining.FindIndex(r => SameRule(r, row) && r.Level == row.Level &&
                        r.Detail == row.Detail && r.Target == row.Target);
                    if (same >= 0) remaining.RemoveAt(same);
                    else candidates.Add(row);
                }
                foreach (var row in candidates)
                {
                    int index = remaining.FindIndex(r => SameRule(r, row));
                    string note;
                    if (index < 0)
                    {
                        result.Added++;
                        note = "本次新增。";
                    }
                    else
                    {
                        var before = remaining[index];
                        remaining.RemoveAt(index);
                        result.Updated++;
                        note = before.Level == row.Level ? "核验内容有变化。" : $"上次为“{before.Label}”。";
                    }
                    changes.Add(new SubmissionCheck(row.Level, row.Title, note + row.Detail, row.Target,
                        row.BlindTitle, row.RuleId, row.Instance));
                }
                foreach (var row in remaining)
                {
                    result.Missing++;
                    changes.Add(new SubmissionCheck(SubmissionLevel.Unknown, row.Title,
                        $"本次未列出，上次为“{row.Label}”。请核对当前检查范围。", ruleId: row.RuleId, instance: row.Instance));
                }
                if (changes.Count != 0) result.Groups.Add(new Group(current.Provider, changes));
            }
            foreach (var old in previous.Groups)
            {
                if (Groups.Any(g => g.Provider.Matches(old.Provider)) || old.Rows.Count == 0) continue;
                result.Missing += old.Rows.Count;
                result.Groups.Add(new Group(old.Provider, old.Rows.Select(r =>
                    new SubmissionCheck(SubmissionLevel.Unknown, r.Title, "本次未按原版本执行此组，请核对检查范围。", ruleId: r.RuleId, instance: r.Instance))));
            }
            return result;
        }

        internal static SubmissionReport Build(DateTime captured, List<SubmissionCheck> file, string text,
            CancellationToken token) => Create(captured, file, text, token, null, false);

        internal static SubmissionReport Create(DateTime captured, List<SubmissionCheck> file, string text,
            CancellationToken token, JournalStandard journal, bool blind) =>
            Refresh(captured, file, text, token, journal, blind, null);

        // The caller supplies a previous snapshot only for the same live document.
        // Never cache Word state, unavailable providers, or the manuscript itself.
        internal static SubmissionReport Refresh(DateTime captured, List<SubmissionCheck> file, string text,
            CancellationToken token, JournalStandard journal, bool blind, SubmissionReport previous)
        {
            token.ThrowIfCancellationRequested();
            return Analyze(captured, file, text, token, journal?.Id, journal?.Name,
                journal?.PolicyForSubmission() ?? new SubmissionPolicy(), blind, previous, journal?.ScriptEnabled == true);
        }

        // Pure evaluator. Only the host owns the document identity. A standalone
        // caller must not pass a previous result from a different document.
        internal static SubmissionReport Analyze(DateTime captured, List<SubmissionCheck> file, string text,
            CancellationToken token, string journalId, string journalName, SubmissionPolicy policy, bool blind,
            SubmissionReport previous, bool scriptEnabled = true)
        {
            token.ThrowIfCancellationRequested();
            if (policy == null) throw new ArgumentNullException(nameof(policy));
            var signature = Signature(text, token);
            int reused = 0;
            bool reuse = previous != null && previous.Blind == blind && previous.journalId == journalId &&
                previous.scriptEnabled == scriptEnabled && previous.citationMode == policy.Citations &&
                (journalName == null || !string.IsNullOrWhiteSpace(journalId)) &&
                signature != null && previous.fingerprint != null && signature.SequenceEqual(previous.fingerprint);
            var groups = new List<Group> { new Group(SubmissionProviders.Host, file) };
            // New providers operate on the same visible-text snapshot. A failed check
            // is reported separately and never counts as a clean result.
            Group Inspect(SubmissionProvider provider)
            {
                token.ThrowIfCancellationRequested();
                string inputs = provider.PolicyInputs(policy);
                if (reuse && inputs != null)
                {
                    foreach (var prior in previous.Groups)
                    {
                        if (!prior.CanReuse(provider) || prior.Inputs != inputs) continue;
                        reused++;
                        return prior.Provider == provider ? prior : new Group(provider, prior.Rows, inputs);
                    }
                }
                string reason = "未获取到可见正文，请确认文档内容后重试。";
                if (provider.Source == SubmissionSource.Manual || !string.IsNullOrWhiteSpace(text))
                {
                    try
                    {
                        var checks = provider.Inspect(text, policy, token);
                        if (checks != null && checks.Count > 0) return new Group(provider, checks, inputs);
                        reason = "未取得可判定的项目，请人工核对。";
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex) when (!(ex is OutOfMemoryException))
                    {
                        reason = "本项未能完成，请重新核验或人工检查。";
                    }
                }
                return new Group(provider, new[] { new SubmissionCheck(SubmissionLevel.Unknown, provider.Name, reason, ruleId: provider.Id + ".unavailable") });
            }
            foreach (var provider in SubmissionProviders.For(policy, blind))
                groups.Add(Inspect(provider));
            token.ThrowIfCancellationRequested();
            return new SubmissionReport(captured, groups, signature, journalId, journalName, policy, blind, reused, scriptEnabled);
        }

        internal static int UniqueOffset(string text, string target)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrWhiteSpace(target)) return -1;
            int index = text.IndexOf(target, StringComparison.Ordinal);
            return index < 0 || text.IndexOf(target, index + 1, StringComparison.Ordinal) >= 0 ? -1 : index;
        }

        internal string ToHtml()
        {
            string Safe(string value) => WebUtility.HtmlEncode(value);
            var html = new StringBuilder("<!doctype html><html lang=\"zh-CN\"><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
                "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none';style-src 'unsafe-inline'\">" +
                "<title>投稿核验清单 · ManuGuide</title><style>" +
                "body{overflow-wrap:anywhere;max-width:760px;margin:32px auto;padding:0 20px;font:15px/1.6 'Segoe UI','Microsoft YaHei',sans-serif;color:#242424}" +
                "h1{font-size:24px;margin:4px 0}h2{font-size:17px;color:#185abd;margin:24px 0 4px;break-after:avoid}" +
                "p,small{color:#505050}article{border-top:1px solid #ddd;padding:10px 0;break-inside:avoid;overflow-wrap:anywhere}" +
                "b{margin-right:12px}em{font-style:normal;color:#815800}.info{color:#555}div{margin-top:3px}" +
                "aside{font-size:13px;color:#36404d;background:#f4f7fa;border-left:3px solid #185abd;padding:9px 12px;margin:12px 0;break-inside:avoid}" +
                "label{display:inline-block;font-size:14px;padding:5px 8px 5px 2px;cursor:pointer}input{accent-color:#185abd}" +
                "input:checked+label{font-weight:600;color:#185abd}input:focus-visible+label{outline:2px solid currentColor}" +
                ".empty{display:none}article.attention em{font-weight:600;color:#9b3100}" +
                "@media screen{#pending:checked~main .clear,#pending:checked~main article.info," +
                "#priority:checked~main section:not(.urgent),#priority:checked~main article:not(.attention){display:none}" +
                "#pending:checked~main .no-pending,#priority:checked~main .no-urgent{display:block}}" +
                "@media print{body{margin:0;padding:0;font-size:11pt}input,label{display:none}}</style><body><small>ManuGuide · ");
            html.Append(Captured.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture))
                .Append("</small><h1>投稿核验清单</h1><strong>").Append(Safe(Summary))
                .Append("</strong><p>").Append(Safe(Blind ? "双盲核验 · " +
                    (exportRequirements.Length == 0 ? "通用要求" : "已应用期刊要求") : JournalLabel))
                .Append(exportRequirements.Length == 0 ? "" : "<br>" + Safe(exportRequirements))
                .Append("</p><p>").Append(Safe(Scope)).Append(" 本清单记录核验时的状态，修改稿件后请重新核验。打印包含全部项目。</p>");
            html.Append("<aside><b>").Append(Safe(CoverageLabel)).Append("</b><br>")
                .Append(Safe(CoverageDetail).Replace("\n", "<br>")).Append("</aside>");
            int urgent = Groups.Sum(g => g.Rows.Count(r => r.Level == SubmissionLevel.Attention));
            void Filter(string id, string name, bool selected = false)
            {
                html.Append("<input type=\"radio\" name=\"scope\" id=\"").Append(id).Append("\"")
                    .Append(selected ? " checked" : "").Append("><label for=\"").Append(id).Append("\">")
                    .Append(Safe(name)).Append("</label>");
            }
            Filter("all", "全部", true);
            Filter("pending", $"待办 {Pending}");
            Filter("priority", $"优先 {urgent}");
            html.Append("<main>");
            if (Pending == 0) html.Append("<p class=\"empty no-pending\">本次没有待办项。</p>");
            if (urgent == 0) html.Append("<p class=\"empty no-urgent\">本次没有优先核对项，仍请检查其他待办。</p>");
            foreach (var group in Groups)
            {
                string kind = group.Rows.Any(r => r.Level == SubmissionLevel.Attention) ? "urgent" :
                    group.Rows.All(r => r.Level == SubmissionLevel.Info) ? "clear" : "pending";
                html.Append("<section class=\"").Append(kind).Append("\" data-check=\"").Append(Safe(group.Provider.Id))
                    .Append("\" data-revision=\"").Append(group.Provider.Revision.ToString(CultureInfo.InvariantCulture))
                    .Append("\"><h2>").Append(Safe(group.Name)).Append("</h2>");
                foreach (var row in group.Rows)
                {
                    string title = group.ExportTitle(row, Blind);
                    html.Append("<article class=\"").Append(row.Level.ToString().ToLowerInvariant())
                        .Append("\" data-rule=\"").Append(Safe(row.RuleId))
                        .Append("\" data-instance=\"").Append(row.Instance.ToString(CultureInfo.InvariantCulture))
                        .Append("\"><b>").Append(Safe(title)).Append("</b><em")
                        .Append(row.Level == SubmissionLevel.Info ? " class=\"info\"" : "")
                        .Append(">").Append(Safe(row.Label)).Append("</em><div>")
                        .Append(Safe(group.ExportDetail(row, Blind))).Append("</div></article>");
                }
                html.Append("</section>");
            }
            return html.Append("</main></body></html>").ToString();
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Threading;
using Manuscript_guide.Services;

[assembly: AssemblyTitle("ManuGuide.Core")]
[assembly: AssemblyVersion("3.9.0.0")]
[assembly: AssemblyFileVersion("3.9.0.0")]

namespace ManuGuide
{
    /// <summary>Offline text analysis. Never consults an active Word window or user settings.</summary>
    public static class ManuscriptAudit
    {
        public static PackageResult CheckPackage(IReadOnlyList<PackageInput> files, string journalPath = null,
            CancellationToken cancellationToken = default(CancellationToken)) =>
            CheckPackage(files, journalPath, cancellationToken, PackagePrivacyScope.None);

        /// <summary>Optionally inspect saved identities, comments and running headers without opening Word.</summary>
        public static PackageResult CheckPackage(IReadOnlyList<PackageInput> files, string journalPath,
            CancellationToken cancellationToken, PackagePrivacyScope privacy)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return PackageAudit.RunSelected(files, ReadJournal(journalPath), null, true, true, cancellationToken, privacy: privacy);
        }

        /// <summary>Inspect the main text and selected files in one read-only, anonymized pass.</summary>
        public static PackageResult CheckSubmission(IReadOnlyList<PackageInput> files, string journalPath = null,
            CancellationToken cancellationToken = default(CancellationToken)) =>
            CheckSubmission(files, journalPath, cancellationToken, PackagePrivacyScope.None);

        /// <summary>Combine submission checks with explicit saved-file privacy checks for selected roles.</summary>
        public static PackageResult CheckSubmission(IReadOnlyList<PackageInput> files, string journalPath,
            CancellationToken cancellationToken, PackagePrivacyScope privacy)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var journal = ReadProfileInput(journalPath, "投稿", out _);
            return PackageAudit.RunSelected(files, journal, null, true, true, cancellationToken, inspectMain: true, privacy: privacy);
        }

        private static JournalStandard ReadJournal(string journalPath) => ReadJournal(journalPath, out _);

        private static JournalStandard ReadJournal(string journalPath, out int fileVersion)
        {
            fileVersion = 0;
            JournalStandard profile = null;
            if (journalPath != null)
            {
                PackageReader.ValidateLocal(journalPath);
                if (!string.Equals(Path.GetExtension(journalPath), ".json", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("请选择导出的期刊 JSON 文件。");
                profile = JournalFile.ReadWithFontValidation(journalPath, false, out fileVersion);
                profile.ClearRepairPermissions();
            }
            return profile;
        }

        // Input errors can include user-defined format names, rule text or a local path.
        // Do not forward their message, inner exception or arbitrary Data to SDK clients.
        private static InvalidDataException ProfileInputError(Exception error, string role)
        {
            bool script = error.Data["ScriptLine"] is int number && number > 0;
            string message = script
                ? role + "规范脚本第 " + (int)error.Data["ScriptLine"] + " 行无效，请在编辑器中核对。"
                : role + "规范无法读取，请检查本机 JSON 文件及其格式。";
            var safe = new InvalidDataException(message);
            safe.Data["ProfileRole"] = role;
            if (script) safe.Data["ScriptLine"] = (int)error.Data["ScriptLine"];
            return safe;
        }

        private static JournalStandard ReadProfileInput(string path, string role, out int version)
        {
            try { return ReadJournal(path, out version); }
            catch (Exception error) when (error is InvalidDataException || error is IOException ||
                error is ArgumentException || error is UnauthorizedAccessException ||
                error is FormatException || error is OverflowException ||
                error is NotSupportedException || error is System.Security.SecurityException)
            {
                throw ProfileInputError(error, role);
            }
        }

        /// <summary>Validate a local profile and optionally dry-run the active rules. No settings are read or written.</summary>
        public static ProfileInspection CheckProfile(string journalPath, string samplePath = null,
            string currentJournalPath = null, CancellationToken cancellationToken = default(CancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (journalPath == null || currentJournalPath != null && samplePath == null)
                throw new ArgumentException("请选择期刊方案。对照时还要提供试跑样稿。");
            var candidate = ReadProfileInput(journalPath, "副本", out int fileVersion);
            var profile = JournalPreflight.Inspect(candidate, fileVersion);
            cancellationToken.ThrowIfCancellationRequested();
            if (samplePath == null) return new ProfileInspection(profile, null, null);
            var current = ReadProfileInput(currentJournalPath, "当前", out _);
            var snapshot = PackageReader.Read(samplePath, cancellationToken);
            JournalTrialResult trial = null;
            if (!snapshot.Evidence.Partial)
            {
                if (snapshot.Text.Length > JournalTrial.MaxCharacters)
                    throw new ArgumentException("试跑样稿超过输入上限。", nameof(samplePath));
                trial = JournalTrial.Run(current, candidate, snapshot.Text, cancellationToken);
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (!snapshot.StillCurrent(cancellationToken)) throw new InvalidDataException("样稿在试跑期间已变化，请重新核对。");
            return new ProfileInspection(profile, trial, snapshot.Evidence);
        }

        public static AuditResult CheckFile(string path, string journalPath = null, bool blind = true,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            var snapshot = PackageReader.Read(path, cancellationToken);
            var result = Analyze(snapshot.Text, snapshot.Evidence, journalPath, blind, cancellationToken);
            if (!snapshot.StillCurrent(cancellationToken)) throw new InvalidDataException("文件在核验期间已变化，请重新检查。");
            return result;
        }

        public static AuditResult CheckText(string text, string journalPath = null, bool blind = true,
            CancellationToken cancellationToken = default(CancellationToken)) =>
            Analyze(text, DocumentEvidence.PlainText, journalPath, blind, cancellationToken);

        private static AuditResult Analyze(string text, DocumentEvidence evidence, string journalPath,
            bool blind, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (text == null || text.Length > 2000000 || (!evidence.Partial && string.IsNullOrWhiteSpace(text)))
                throw new InvalidDataException("请提供非空正文，最多 200 万个字符。");
            var profile = ReadJournal(journalPath);
            var scope = new List<SubmissionCheck>
            {
                new SubmissionCheck(SubmissionLevel.Unknown, "离线文字核验",
                    "未连接 Word，未核验实时修订、批注、对象、属性、术语字形或版式。请在 Word 中复查。",
                    ruleId: "word.offline")
            };
            scope.Add(new SubmissionCheck(evidence.Partial ? SubmissionLevel.Unknown : SubmissionLevel.Info,
                "可见正文范围", evidence.Summary + (evidence.Source == "DOCX" ? DocumentEvidence.DocxScope : ""),
                ruleId: "word.scope"));
            if (evidence.Revisions > 0)
                scope.Add(new SubmissionCheck(SubmissionLevel.Review, "正文未决修订",
                    DocumentEvidence.RevisionNotice, ruleId: "word.revisions"));
            var report = SubmissionReport.Create(DateTime.Now, scope, evidence.Partial ? null : text,
                cancellationToken, profile, blind);
            cancellationToken.ThrowIfCancellationRequested();
            return new AuditResult(report, evidence);
        }
    }

    /// <summary>Anonymous diagnostics. Does not retain a profile, sample, comparison or local path.</summary>
    public sealed class ProfileInspection
    {
        public int FormatVersion { get; }
        public string Compatibility { get; }
        public int WarningCount { get; }
        public int ReviewCount { get; }
        public int UnknownCount { get; }
        public bool TrialPerformed { get; }
        public bool Compared { get; }
        public int AddedReviews { get; }
        public int ContinuingReviews { get; }
        public int NoLongerTriggered { get; }
        public int OutsideScope { get; }
        public int Indeterminate { get; }
        public string Summary { get; }
        public string Details { get; }
        public string Html { get; }

        internal ProfileInspection(JournalPreflight profile, JournalTrialResult trial, DocumentEvidence evidence)
        {
            FormatVersion = profile.FileVersion;
            Compatibility = profile.Compatibility;
            WarningCount = profile.WarningCount;
            TrialPerformed = trial != null;
            Compared = trial?.Delta != null;
            AddedReviews = trial?.Delta?.Added ?? 0;
            ContinuingReviews = trial?.Delta?.Continuing ?? 0;
            NoLongerTriggered = trial?.Delta?.Cleared ?? 0;
            OutsideScope = trial?.Delta?.Outside ?? 0;
            Indeterminate = trial?.Delta?.Indeterminate ?? 0;
            ReviewCount = (trial?.ReviewCount ?? 0) + (evidence?.Revisions > 0 ? 1 : 0);
            UnknownCount = evidence?.Partial == true ? 1 : trial?.UnknownCount ?? 0;
            string status = trial != null ? trial.Summary : evidence?.Partial == true
                ? "试跑未完成，无法确认样稿的正文范围。" : "仅检查规范，未提供样稿。";
            Summary = profile.Summary + Environment.NewLine + status;
            Details = profile.Details;
            if (evidence != null) Details += Environment.NewLine + Environment.NewLine + evidence.Summary;
            if (evidence?.Revisions > 0)
            {
                Summary += Environment.NewLine + "样稿含未决修订，请复核。";
                Details += Environment.NewLine + DocumentEvidence.RevisionNotice;
            }
            if (trial != null) Details += Environment.NewLine + Environment.NewLine + trial.Details;
            Details += Environment.NewLine + Environment.NewLine +
                "离线预检不会导入或启用规范。未核验 Word 字体可用性、实际版式或修复效果。";
            Html = "<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
                "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none';style-src 'unsafe-inline'\">" +
                "<title>ManuGuide 期刊规范预检</title><style>:root{color-scheme:light dark}" +
                "body{max-width:46rem;margin:2rem auto;padding:0 1.2rem;font:16px/1.75 'Segoe UI','Microsoft YaHei UI',sans-serif}" +
                "header{border-top:3px solid #3679bc;padding-top:1rem}h1{font-size:1.5rem;margin:.2rem 0}" +
                "p{white-space:pre-wrap;overflow-wrap:anywhere}main{border-top:1px solid #8888}" +
                "@media print{:root{color-scheme:light}body{font-size:11pt;margin:0}}</style></head>" +
                "<body><header>ManuGuide<h1>期刊规范预检</h1><p>" + WebUtility.HtmlEncode(Summary) +
                "</p></header><main><p>" + WebUtility.HtmlEncode(Details) + "</p></main></body></html>";
        }
    }

    /// <summary>Contains the redacted report, counts and stable IDs. No manuscript snapshot or path.</summary>
    public sealed class AuditResult
    {
        internal AuditResult(SubmissionReport report, DocumentEvidence evidence)
        {
            Evidence = evidence;
            Summary = report.Summary;
            Html = report.ToHtml();
            var textRows = report.Groups.Skip(1).SelectMany(group => group.Rows).ToList();
            TextReviewCount = textRows.Count(row => row.Level == SubmissionLevel.Attention || row.Level == SubmissionLevel.Review);
            TextUnknownCount = textRows.Count(row => row.Level == SubmissionLevel.Unknown);
            TextCheckIds = textRows.Select(row => row.CheckId).ToList().AsReadOnly();
        }

        public DocumentEvidence Evidence { get; }
        public string Summary { get; }
        public string Html { get; }
        public int TextReviewCount { get; }
        public int TextUnknownCount { get; }
        public IReadOnlyList<string> TextCheckIds { get; }
    }
}

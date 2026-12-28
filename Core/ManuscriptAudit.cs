using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using Manuscript_guide.Services;

[assembly: AssemblyTitle("ManuGuide.Core")]
[assembly: AssemblyVersion("3.4.0.0")]
[assembly: AssemblyFileVersion("3.4.0.0")]

namespace ManuGuide
{
    /// <summary>Offline text analysis. Never consults an active Word window or user settings.</summary>
    public static class ManuscriptAudit
    {
        public static PackageResult CheckPackage(IReadOnlyList<PackageInput> files, string journalPath = null,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();
            return PackageAudit.Run(files, ReadJournal(journalPath), cancellationToken);
        }

        private static JournalStandard ReadJournal(string journalPath)
        {
            JournalStandard profile = null;
            if (journalPath != null)
            {
                PackageReader.ValidateLocal(journalPath);
                if (!string.Equals(Path.GetExtension(journalPath), ".json", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("请选择导出的期刊 JSON 文件。");
                profile = JournalFile.ReadWithFontValidation(journalPath, false);
                profile.ClearRepairPermissions();
            }
            return profile;
        }

        public static AuditResult CheckFile(string path, string journalPath = null, bool blind = true,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            var snapshot = PackageReader.Read(path, cancellationToken);
            var result = CheckText(snapshot.Text, journalPath, blind, cancellationToken);
            if (!snapshot.StillCurrent()) throw new InvalidDataException("文件在核验期间已变化，请重新检查。");
            return result;
        }

        public static AuditResult CheckText(string text, string journalPath = null, bool blind = true,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(text) || text.Length > 2000000)
                throw new InvalidDataException("请提供非空正文，最多 200 万个字符。");
            var profile = ReadJournal(journalPath);
            var scope = new List<SubmissionCheck>
            {
                new SubmissionCheck(SubmissionLevel.Unknown, "离线文字核验",
                    "仅核对传入的文字和已启用的投稿要求。未连接 Word，未核验实时修订、批注、对象、属性、术语字形或版式。请在 Word 中复查。",
                    ruleId: "word.offline")
            };
            var report = SubmissionReport.Create(DateTime.Now, scope, text, cancellationToken, profile, blind);
            return new AuditResult(report);
        }
    }

    /// <summary>Contains the redacted report, counts and stable IDs. No manuscript snapshot or path.</summary>
    public sealed class AuditResult
    {
        internal AuditResult(SubmissionReport report)
        {
            Summary = report.Summary;
            Html = report.ToHtml();
            var textRows = report.Groups.Skip(1).SelectMany(group => group.Rows).ToList();
            TextReviewCount = textRows.Count(row => row.Level == SubmissionLevel.Attention || row.Level == SubmissionLevel.Review);
            TextUnknownCount = textRows.Count(row => row.Level == SubmissionLevel.Unknown);
            TextCheckIds = textRows.Select(row => row.CheckId).ToList().AsReadOnly();
        }

        public string Summary { get; }
        public string Html { get; }
        public int TextReviewCount { get; }
        public int TextUnknownCount { get; }
        public IReadOnlyList<string> TextCheckIds { get; }
    }
}

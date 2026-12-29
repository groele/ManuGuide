using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Reuse the main file snapshot held by PackageAudit. Never reopen a source or
    // mix a fresh Word selection with the bytes used to inspect the attachments.
    internal static class SubmissionPackage
    {
        internal static void AppendMain(List<PackageFinding> rows, string visible, string source,
            JournalStandard journal, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var report = SubmissionReport.Create(DateTime.UtcNow, new List<SubmissionCheck>(),
                visible, token, journal, true);
            int modules = 0;
            foreach (var group in report.Groups)
            {
                token.ThrowIfCancellationRequested();
                if (group.Provider.Source == SubmissionSource.Word) continue;
                ++modules;
                foreach (var row in group.Rows)
                {
                    // Show the outcome of every conditional declaration, including
                    // exclusions, so a template cannot silently skip an author decision.
                    if (row.Level == SubmissionLevel.Info && group.Provider.Id != "declarations.conditional") continue;
                    string level = row.Level == SubmissionLevel.Info ? "Info" :
                        row.Level == SubmissionLevel.Unknown ? "Unknown" : "Review";
                    string priority = row.Level == SubmissionLevel.Attention ? "优先核对 · " : "";
                    rows.Add(new PackageFinding(level, source + " · " + priority + group.ExportTitle(row, true),
                        group.ExportDetail(row, true)));
                }
            }
            rows.Add(new PackageFinding("Info", source + " · 投稿核验范围",
                "已按双盲模式检查 " + modules + " 组主稿项目（" +
                string.Join("、", report.Groups.Where(g => g.Provider.Source != SubmissionSource.Word).Select(g => g.Name)) +
                "）。以上主稿项目只核对已保存文字。请在 Word 中复核属性、实时批注、格式与修复结果。"));
        }
    }
}

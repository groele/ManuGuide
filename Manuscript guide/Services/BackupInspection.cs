using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml;

namespace Manuscript_guide.Services
{
    // Read-only diagnostics. Expensive reads and DOCX validation run off Word's STA.
    internal sealed class BackupInspection
    {
        internal int Count { get; private set; }
        internal int Verified { get; private set; }
        internal int Legacy { get; private set; }
        internal int Failed => Count - Verified - Legacy;
        internal int Protected { get; private set; }
        internal string Location { get; private set; }
        internal string Explanation { get; private set; }
        internal string[] Issues { get; private set; }
        internal BackupIdentity.Transfer Transfer { get; private set; }

        private static bool CannotVerify(Exception ex) => ex is InvalidDataException || ex is IOException ||
            ex is InvalidOperationException || ex is UnauthorizedAccessException || ex is XmlException ||
            ex is System.IO.FileFormatException || ex is ArgumentException || ex is NotSupportedException;

        internal static BackupInspection Scan(string path, string recovery, string target, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var identity = BackupIdentity.Resolve(path, recovery);
            var entries = BackupTimeline.List(path, recovery, token);
            var report = new BackupInspection { Count = entries.Count, Location = identity.Folders.Home };
            var issues = new List<string>();
            BackupEntry example = null;
            foreach (var entry in entries)
            {
                token.ThrowIfCancellationRequested();
                string title = entry.When + " · " + entry.Kind;
                if (entry.Details.Unavailable)
                {
                    report.Protected++;
                    issues.Add(title + "　备注不可读，已保护");
                }
                if (!entry.HasDigest)
                {
                    report.Legacy++;
                    issues.Add(title + "　旧版副本缺少校验值");
                    continue;
                }
                try
                {
                    PackageReader.VersionText(entry.Read(token), token);
                    entry.CheckUnchanged();
                    report.Verified++;
                    if (example == null && entry.BelongsTo(identity.Folders)) example = entry;
                }
                catch (Exception error) when (CannotVerify(error))
                {
                    issues.Add(title + "　无法读取或校验失败");
                }
            }
            report.Issues = issues.ToArray();
            if (target == null)
                report.Explanation = entries.Count == 0 ? "未找到本稿备份。移动稿件后可按原路径查找。" :
                    "检查了文件校验值和 DOCX 正文。请在 Word 中核对重要版本的图片、批注和修订。";
            else
            {
                try
                {
                    report.Transfer = BackupIdentity.Transfer.Preview(identity, target, example, token);
                    report.Explanation = (report.Transfer.Resuming ? "上次接续中断，原备份仍保留。已重新检查。\n" : "") +
                        (report.Transfer.ExactMatch
                            ? "当前文件与所核对的副本完全相同。请确认它是移动后的原稿。"
                            : "当前文件与副本的校验值不同。若这是另一份稿件，请返回时间线。");
                }
                catch (Exception error) when (CannotVerify(error))
                {
                    report.Explanation = error is IOException || error is InvalidOperationException
                        ? error.Message : "无法核实新旧稿件，已保留独立历史。";
                }
            }
            token.ThrowIfCancellationRequested();
            return report;
        }
    }
}

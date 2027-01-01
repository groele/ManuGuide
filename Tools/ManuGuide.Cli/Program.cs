using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using Manuscript_guide.Services;

[assembly: AssemblyTitle("ManuGuide.Cli")]
[assembly: AssemblyVersion("4.5.0.0")]
[assembly: AssemblyFileVersion("4.5.0.0")]

namespace ManuGuide
{
    internal static class Program
    {
        private const string Help =
@"ManuGuide 4.5.0 · 本地只读核验
  ManuGuide.Cli profile PROFILE.json [--sample FILE [--compare CURRENT.json]] [--out REPORT.html]
  ManuGuide.Cli text MAIN [--journal PROFILE.json] [--out REPORT.html]
  ManuGuide.Cli submit MAIN [--captions FILE] [--supplement FILE] [--response FILE] [--journal PROFILE.json] [--privacy main|all] [--out REPORT.html [--view full|pending]]
  ManuGuide.Cli package MAIN [--captions FILE] [--supplement FILE] [--response FILE] [--journal PROFILE.json] [--privacy main|all] [--out REPORT.html [--view full|pending]]

profile 预检查重、冲突与兼容性，可选最多 50,000 个 UTF-16 单元的纯文字试跑。--compare 需要样稿，指定当前方案。
输入本机 DOCX 或 UTF-8 TXT，附件参数可多次指定。text 默认双盲，使用期刊方案的投稿要求。
submit 使用同一份主稿快照，一并核对主稿投稿要求和交稿文件。手动核对项或适用性待确认时返回 2。
package 核对图表编号、标题、跨文件缩写释义和交稿残留。指定期刊可附加跨文件术语与大小写核对。期刊脚本可指定材料份数、文章类型和研究条件。只读已保存内容，不启动 Word，不检查实时批注、属性或版式。
DOCX 显示主文档结构，未决修订按最终文字读取并提示复核。正文范围不确定时返回 2。
--privacy main 为主稿增加文件隐私复查，all 同时检查全部附件。仅核对已保存内容，TXT 只检查文字。未指定时保持原有核对范围。
submit 和 package 可在导出时用 --view pending 只列未核验和待确认项。默认导出完整清单，筛选不改变退出码。
默认仅输出摘要。--out 只新建本机 HTML 文件，不覆盖已有文件。Ctrl+C 可取消。
profile 退出码按副本及样稿判定，当前方案仅作对照。
退出码 0 表示所选文字检查无待办，1 表示有待确认，2 表示覆盖不完整，3 表示输入或执行失败，130 表示取消。";

        private static int Main(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            if (args.Length == 1 && (args[0] == "--help" || args[0] == "-h"))
            { Console.WriteLine(Help); return 0; }
            if (args.Length < 2 || args.Length % 2 != 0 || (args[0] != "text" && args[0] != "package" && args[0] != "submit" && args[0] != "profile"))
            { Console.Error.WriteLine(Help); return 3; }
            using (var source = new CancellationTokenSource())
            {
                ConsoleCancelEventHandler stop = (s, e) => { e.Cancel = true; source.Cancel(); };
                Console.CancelKeyPress += stop;
                try { return Run(args, source.Token); }
                catch (OperationCanceledException) { Console.Error.WriteLine("已取消核验。"); return 130; }
                catch (InvalidDataException error) when (error.Data["ProfileRole"] is string)
                {
                    Console.Error.WriteLine(error.Message);
                    return 3;
                }
                catch (ArgumentException error) when (args[0] == "profile" && error.ParamName == "samplePath")
                {
                    Console.Error.WriteLine("请提供最多 50,000 个 UTF-16 单元的短样稿。");
                    return 3;
                }
                catch (Exception ex) when (!(ex is OutOfMemoryException))
                {
                    Console.Error.WriteLine("核验未完成。请检查参数、本地文件、期刊方案及输出文件名。已有报告不能覆盖。");
                    return 3;
                }
                finally { Console.CancelKeyPress -= stop; }
            }
        }

        private static int Run(string[] args, CancellationToken token)
        {
            bool submission = args[0] == "submit";
            bool package = submission || args[0] == "package";
            bool profile = args[0] == "profile";
            string sample = null, current = null;
            string journal = null, output = null, view = null;
            var privacy = PackagePrivacyScope.None;
            var inputs = new List<PackageInput> { new PackageInput(PackageRole.Main, args[1]) };
            for (int i = 2; i < args.Length; i += 2)
            {
                string value = args[i + 1];
                if (string.IsNullOrWhiteSpace(value) || value.StartsWith("--", StringComparison.Ordinal))
                    throw new ArgumentException();
                switch (args[i])
                {
                    case "--privacy" when package && privacy == PackagePrivacyScope.None && (value == "main" || value == "all"):
                        privacy = value == "main" ? PackagePrivacyScope.Main : PackagePrivacyScope.All;
                        break;
                    case "--view" when package && view == null && (value == "full" || value == "pending"):
                        view = value; break;
                    case "--out" when output == null: output = value; break;
                    case "--journal" when !profile && journal == null: journal = value; break;
                    case "--sample" when profile && sample == null: sample = value; break;
                    case "--compare" when profile && current == null: current = value; break;
                    case "--captions" when package: inputs.Add(new PackageInput(PackageRole.Captions, value)); break;
                    case "--supplement" when package: inputs.Add(new PackageInput(PackageRole.Supplement, value)); break;
                    case "--response" when package: inputs.Add(new PackageInput(PackageRole.Response, value)); break;
                    default: throw new ArgumentException();
                }
            }
            if (view != null && output == null) throw new ArgumentException();
            string validatedOutput = output == null ? null : ValidateOutputPath(output);
            string html, summary;
            int status;
            if (profile)
            {
                var result = ManuscriptAudit.CheckProfile(args[1], sample, current, token);
                html = result.Html;
                summary = result.Summary + Environment.NewLine + result.Details;
                status = result.UnknownCount > 0 ? 2 : result.WarningCount + result.ReviewCount > 0 ? 1 : 0;
            }
            else if (package)
            {
                if (inputs.Count > PackageAudit.MaxFiles) throw new ArgumentException();
                var result = submission ? ManuscriptAudit.CheckSubmission(inputs, journal, token, privacy) :
                    ManuscriptAudit.CheckPackage(inputs, journal, token, privacy);
                html = output == null ? null : view == "pending" ? result.ToPendingHtml() : result.ToHtml();
                summary = result.Summary + (result.EvidenceSummary.Length == 0 ? "" : Environment.NewLine + result.EvidenceSummary);
                status = !result.Complete ? 2 : result.ReviewCount > 0 ? 1 : 0;
            }
            else
            {
                var result = ManuscriptAudit.CheckFile(args[1], journal, true, token);
                html = result.Html;
                int pending = result.TextReviewCount + (result.Evidence.Revisions > 0 ? 1 : 0);
                summary = $"离线核验  ·  需核对 {pending}  ·  文字未核验 {result.TextUnknownCount}  ·  不含 Word 实时状态";
                summary += Environment.NewLine + result.Evidence.Summary;
                if (result.Evidence.Revisions > 0) summary += Environment.NewLine + "有未决修订，请确认投稿版本。";
                status = result.Evidence.Partial || result.TextUnknownCount > 0 ? 2 :
                    pending > 0 ? 1 : 0;
            }
            token.ThrowIfCancellationRequested();
            if (validatedOutput != null) Save(validatedOutput, html, token);
            Console.WriteLine(summary);
            return status;
        }

        private static string ValidateOutputPath(string output)
        {
            string path = Path.GetFullPath(output);
            if (path.StartsWith(@"\\", StringComparison.Ordinal) || path.IndexOf(':', 2) >= 0 ||
                !string.Equals(Path.GetExtension(path), ".html", StringComparison.OrdinalIgnoreCase) ||
                File.Exists(path) || Directory.Exists(path))
                throw new ArgumentException();
            var parent = new DirectoryInfo(Path.GetDirectoryName(path));
            if (!parent.Exists) throw new ArgumentException();
            var drive = new DriveInfo(parent.Root.FullName);
            if (drive.DriveType != DriveType.Fixed && drive.DriveType != DriveType.Removable)
                throw new ArgumentException();
            const FileAttributes disallowed = FileAttributes.ReparsePoint | FileAttributes.Offline |
                (FileAttributes)0x40000 | (FileAttributes)0x400000;
            var chain = new Stack<DirectoryInfo>();
            for (var d = parent; d != null; d = d.Parent) chain.Push(d);
            foreach (var dir in chain)
                if ((dir.Attributes & disallowed) != 0)
                    throw new ArgumentException();
            return path;
        }

        private static void Save(string path, string html, CancellationToken token)
        {
            path = ValidateOutputPath(path);
            var parent = new DirectoryInfo(Path.GetDirectoryName(path));
            string temporary = Path.Combine(parent.FullName, ".manuguide-" + Guid.NewGuid().ToString("N") + ".tmp");
            bool created = false;
            try
            {
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    created = true;
                    var data = new UTF8Encoding(false, true).GetBytes(html);
                    stream.Write(data, 0, data.Length);
                    stream.Flush(true);
                }
                token.ThrowIfCancellationRequested();
                File.Move(temporary, path);
                created = false;
            }
            finally
            {
                if (created)
                {
                    try { if (File.Exists(temporary)) File.Delete(temporary); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
        }
    }
}

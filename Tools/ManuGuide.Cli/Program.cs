using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using Manuscript_guide.Services;

[assembly: AssemblyTitle("ManuGuide.Cli")]
[assembly: AssemblyVersion("3.4.0.0")]
[assembly: AssemblyFileVersion("3.4.0.0")]

namespace ManuGuide
{
    internal static class Program
    {
        private const string Help =
@"ManuGuide 3.4 · 本地只读核验
  ManuGuide.Cli text MAIN [--journal PROFILE.json] [--out REPORT.html]
  ManuGuide.Cli package MAIN [--captions FILE] [--supplement FILE] [--response FILE] [--journal PROFILE.json] [--out REPORT.html]

输入本机 DOCX 或 UTF-8 TXT，附件参数可多次指定。text 默认双盲，使用期刊方案的投稿要求。
package 核对图表编号、标题、跨文件缩写释义和交稿残留。指定期刊可附加跨文件术语与大小写核对。只读已保存内容，不启动 Word，不检查实时批注、属性或版式。
默认仅输出摘要。--out 只新建本机 HTML 文件，不覆盖已有文件。Ctrl+C 可取消。
退出码 0 表示所选文字检查无待办，1 表示有待确认，2 表示覆盖不完整，3 表示输入或执行失败，130 表示取消。";

        private static int Main(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            if (args.Length == 1 && (args[0] == "--help" || args[0] == "-h"))
            { Console.WriteLine(Help); return 0; }
            if (args.Length < 2 || args.Length % 2 != 0 || (args[0] != "text" && args[0] != "package"))
            { Console.Error.WriteLine(Help); return 3; }
            using (var source = new CancellationTokenSource())
            {
                ConsoleCancelEventHandler stop = (s, e) => { e.Cancel = true; source.Cancel(); };
                Console.CancelKeyPress += stop;
                try { return Run(args, source.Token); }
                catch (OperationCanceledException) { Console.Error.WriteLine("已取消核验。"); return 130; }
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
            bool package = args[0] == "package";
            string journal = null, output = null;
            var inputs = new List<PackageInput> { new PackageInput(PackageRole.Main, args[1]) };
            for (int i = 2; i < args.Length; i += 2)
            {
                string value = args[i + 1];
                if (string.IsNullOrWhiteSpace(value) || value.StartsWith("--", StringComparison.Ordinal))
                    throw new ArgumentException();
                switch (args[i])
                {
                    case "--out" when output == null: output = value; break;
                    case "--journal" when journal == null: journal = value; break;
                    case "--captions" when package: inputs.Add(new PackageInput(PackageRole.Captions, value)); break;
                    case "--supplement" when package: inputs.Add(new PackageInput(PackageRole.Supplement, value)); break;
                    case "--response" when package: inputs.Add(new PackageInput(PackageRole.Response, value)); break;
                    default: throw new ArgumentException();
                }
            }
            string html, summary;
            int status;
            if (package)
            {
                if (inputs.Count > PackageAudit.MaxFiles) throw new ArgumentException();
                var result = ManuscriptAudit.CheckPackage(inputs, journal, token);
                html = result.ToHtml();
                summary = result.Summary;
                status = !result.Complete ? 2 : result.ReviewCount > 0 ? 1 : 0;
            }
            else
            {
                var result = ManuscriptAudit.CheckFile(args[1], journal, true, token);
                html = result.Html;
                summary = $"离线文字核验  ·  需核对 {result.TextReviewCount}  ·  未核验 {result.TextUnknownCount}  ·  不含 Word 实时状态";
                status = result.TextUnknownCount > 0 ? 2 : result.TextReviewCount > 0 ? 1 : 0;
            }
            token.ThrowIfCancellationRequested();
            if (output != null) Save(output, html, token);
            Console.WriteLine(summary);
            return status;
        }

        private static void Save(string output, string html, CancellationToken token)
        {
            string path = Path.GetFullPath(output);
            if (path.StartsWith(@"\\", StringComparison.Ordinal) || path.IndexOf(':', 2) >= 0 ||
                !string.Equals(Path.GetExtension(path), ".html", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException();
            var parent = new DirectoryInfo(Path.GetDirectoryName(path));
            var drive = new DriveInfo(parent.Root.FullName);
            if (drive.DriveType != DriveType.Fixed && drive.DriveType != DriveType.Removable)
                throw new ArgumentException();
            var chain = new Stack<DirectoryInfo>();
            for (var d = parent; d != null; d = d.Parent) chain.Push(d);
            foreach (var dir in chain)
                if ((dir.Attributes & (FileAttributes.ReparsePoint | FileAttributes.Offline)) != 0)
                    throw new ArgumentException();
            string temporary = Path.Combine(parent.FullName, ".manuguide-" + Guid.NewGuid().ToString("N") + ".tmp");
            bool created = false;
            try
            {
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    created = true;
                    var data = new UTF8Encoding(false, true).GetBytes(html);
                    stream.Write(data, 0, data.Length);
                }
                token.ThrowIfCancellationRequested();
                File.Move(temporary, path);
                created = false;
            }
            finally { if (created) File.Delete(temporary); }
        }
    }
}

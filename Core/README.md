# ManuGuide Offline 3.0.0

Windows 本地文字核验工具，面向编辑、实验室模板维护和批处理。需要 .NET Framework 4.7.2 或兼容的更高版本，不需要 Word、VSTO、Python 或联网。解压到本机，保持 ManuGuide.Cli.exe 与 ManuGuide.Core.dll 在同一目录。程序采用与 Word 安装包相同的自签名证书。请从发行页下载并核对校验值。

## 直接试用

在解压目录的 PowerShell 中运行。随包提供虚构稿件，字数限额特意设得很低，独立图注故意缺少图 2。下列命令会在当前目录分别新建两个报告。

~~~powershell
./ManuGuide.Cli.exe text sample/main.txt --journal sample/journal.json --out submission.html
./ManuGuide.Cli.exe package sample/main.txt --captions sample/captions.txt --supplement sample/support.txt --response sample/response.txt --out figures.html
~~~

若文件名已存在，请改用新文件名。省略 --out 时只打印概要。按 Ctrl+C 取消。所有命令仅读取显式选择的文件，不写入原稿。读取当前磁盘版本，请先保存编辑。

| 退出码 | 含义 |
|---|---|
| 0 | 本命令覆盖的文字项目未产生待办 |
| 1 | 有优先核对或待确认项 |
| 2 | 选择的检查存在未核验项，或多文件输入不完整 |
| 3 | 参数不正确、无法读取单稿或输出失败 |
| 130 | 已取消 |

text 的退出码只统计纯文字检查。HTML 中会额外列出未连接 Word 的限制，因此总计可能多一条未核验。该命令默认使用双盲输出。--journal 接收从插件导出的期刊 JSON，应用已启用脚本中的章节、摘要、声明、正文和引文要求。离线模式不执行术语替换、字体检查或自动修复。

package 使用一份主稿和可选的独立图注、补充材料、回复信，附件参数可重复。主图、补图、主表、补表分开核对。回复信仅辅助核对引用目标。标题比较限于显式 Title、Manuscript title、论文标题或稿件标题标签。只接受本机 DOCX 和 UTF-8 TXT。支持数字 1 至 9999 和最多 100 项的连续范围。合计最多 20 份文件、800 万字符，每份最多 200 万字符。DOCX 上限 64 MiB。对未解析的域、不支持的修订、含糊图注和不可读文件会提示范围受限或终止。

仅读取 Word 主文档保存的文字。域结果不会更新，排版、样式继承、公式、图像、页眉页脚、脚注、文本框、修订及文件属性请在 Word 中复核。工具不会证明图像真实存在、文献真实可靠、稿件完全匿名或符合目标期刊全部要求。分享报告之前仍应检查内容。

## 复用分析库

引用 ManuGuide.Core.dll。以下示例使用 C# 和 .NET Framework 4.7.2。API 接受取消令牌。调用方负责安全保存报告，避免在日志中记录路径与原稿。

~~~csharp
using System.Threading;
using ManuGuide;
using Manuscript_guide.Services;

var token = CancellationToken.None;
AuditResult single = ManuscriptAudit.CheckFile("main.docx", "journal.json", true, token);
string report = single.Html;
var package = PackageAudit.Run(new[] {
    new PackageInput(PackageRole.Main, "main.docx"),
    new PackageInput(PackageRole.Captions, "captions.txt")
}, token);
string comparison = package.ToHtml();
~~~

已有纯文本可以使用 ManuscriptAudit.CheckText。核验编号见 TextCheckIds，末尾实例顺序只在同一规范中有意义。库的文字分析方法不访问 Word 或全局插件设置。PackageReader.ReadText 仅返回提取的正文，调用者须自行保护内容。

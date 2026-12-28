# ManuGuide Offline 3.4.0

Windows 本地文字核验工具，面向编辑、实验室模板维护和批处理。需要 .NET Framework 4.7.2 或兼容的更高版本，不需要 Word、VSTO、Python 或联网。解压到本机，保持 ManuGuide.Cli.exe 与 ManuGuide.Core.dll 在同一目录。程序采用与 Word 安装包相同的自签名证书。请从发行页下载并核对校验值。

稿件 Git 版本管理和手动同步在 Word 面板中提供。独立工具不会提交、读取版本库或连接网盘。

## 直接试用

在解压目录的 PowerShell 中运行。随包提供虚构稿件，字数限额特意设得很低，独立图注故意缺少图 2，并用 afm 演示与主稿 AFM 的差异。补充材料含 [REF] 标记。下列命令会在当前目录分别新建两个报告。

~~~powershell
./ManuGuide.Cli.exe text sample/main.txt --journal sample/journal.json --out submission.html
./ManuGuide.Cli.exe package sample/main.txt --captions sample/captions.txt --supplement sample/support.txt --response sample/response.txt --journal sample/journal.json --out figures.html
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

两个命令都检查常见交叉引用错误、草稿标记和模板提示语。text 将交稿残留单独列为 text.readiness 组。package 按文件列出问题和段号。可选参数 --journal 在 package 中启用期刊手工与脚本用词核对，按规则标出文件角色、次数和问题段，并列出推荐写法的对照文件。报告不输出规则原词。略过可识别的文献列表，正斜体仍需在 Word 核对。纯字形方案没有文字要求时，状态为未核验。省略 --journal 可关闭用词检查。交稿残留每份最多检查 5 万处候选，用词规则全组合计最多 50 万次候选比较。超过上限时应分组处理。

package 使用一份主稿和可选的独立图注、补充材料、回复信，附件参数可重复。主图、补图、主表、补表分开核对。回复信仅辅助核对引用目标。标题比较限于显式 Title、Manuscript title、论文标题或稿件标题标签。只接受本机 DOCX 和 UTF-8 TXT。支持数字 1 至 9999 和最多 100 项的连续范围。合计最多 20 份文件、800 万字符，每份最多 200 万字符。DOCX 上限 64 MiB。对未解析的域、不支持的修订、含糊图注和不可读文件会提示范围受限或终止。

仅读取 Word 主文档保存的文字。域结果不会更新，排版、样式继承、公式、图像、页眉页脚、脚注、文本框、修订及文件属性请在 Word 中复核。工具不会证明图像真实存在、文献真实可靠、稿件完全匿名或符合目标期刊全部要求。分享报告之前仍应检查内容。

## 3.4 新增选项

text 支持 v1、v2 和含来源资料的 v3 期刊 JSON。使用一行 scope exclude_methods 排除独立方法章节（含标题），或用 scope include_captions 加入独立图表注（不含总标题）。二者可组合，没有上限时只估算。找不到指定的独立章节或方法范围歧义时不出限额结论。主稿内嵌表格和行内图注随所属章节计算。来源、维护日期和规范版本不进入报告。

package 对主稿、独立图注和补充材料中的明确英文释义进行交叉检查，回复信和识别出的参考文献不参与。同一缩写有不同全称时只提示复核。缩写须为 3 至 8 个大写英文字母，紧跟英文全称，按词首字母匹配。连接词或非标准缩写可能无法识别。超过 5 万处候选、4096 种缩写或 50 个冲突会提示范围受限。命令行不读取 Word 的缩写例外设置，报告仅给出文件角色和段号。

## 复用分析库

引用 ManuGuide.Core.dll。以下示例使用 C# 和 .NET Framework 4.7.2。API 接受取消令牌。调用方负责安全保存报告，避免在日志中记录路径与原稿。

~~~csharp
using System.Threading;
using ManuGuide;
using Manuscript_guide.Services;

var token = CancellationToken.None;
AuditResult single = ManuscriptAudit.CheckFile("main.docx", "journal.json", true, token);
string report = single.Html;
var package = ManuscriptAudit.CheckPackage(new[] {
    new PackageInput(PackageRole.Main, "main.docx"),
    new PackageInput(PackageRole.Captions, "captions.txt")
}, "journal.json", token);
string comparison = package.ToHtml();
~~~

原有 PackageAudit.Run(files, token) 继续可用。直接调用 PackageAudit.Run(files, journal, acronymExceptions, token) 可传入由逗号、分号或空白分隔的缩写例外，不区分大小写。直接传入方案对象可使用 PackageAudit.Run(files, journal, token)。已有纯文本可以使用 ManuscriptAudit.CheckText。核验编号见 TextCheckIds，末尾实例顺序只在同一规范中有意义。库的文字分析方法不访问 Word 或全局插件设置。PackageReader.ReadText 仅返回提取的正文，调用者须自行保护内容。

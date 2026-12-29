# ManuGuide Offline 3.9.0

Windows 本地文字核验工具，面向编辑、实验室模板维护和批处理。需要 .NET Framework 4.7.2 或兼容的更高版本，不需要 Word、VSTO、Python 或联网。解压到本机，保持 ManuGuide.Cli.exe 与 ManuGuide.Core.dll 在同一目录。程序采用与 Word 安装包相同的自签名证书。请从发行页下载并核对校验值。

稿件 Git 版本管理和手动同步在 Word 面板中提供。独立工具不会提交、读取版本库或连接网盘。

## 一次核对主稿和交稿材料

在离线工具的解压目录运行以下命令。随包示例故意留有若干问题，使用新文件名保存报告。

~~~powershell
./ManuGuide.Cli.exe submit sample/main.txt --journal sample/journal.json --captions sample/captions.txt --supplement sample/support.txt --response sample/response.txt --out submission-package.html
~~~

submit 将单份主稿的双盲文字检查和多文件核对合并到一份匿名清单。每个文件只解析一次，回复信中的文字不能代替主稿声明。输入仍限已保存的 DOCX 和 UTF-8 TXT。缺件或份数超限等已确定的待确认项返回 1。读取受限或研究条件未定等未核验项返回 2，优先于 1。仅检查跨文件内容可用 package，仅检查主稿文字可用 text。附件的份数检查只在 package 或 submit 生效。

### 按交稿角色复查隐私

~~~powershell
./ManuGuide.Cli.exe package sample/main.txt --response sample/response.txt --privacy main --out main-review.html
./ManuGuide.Cli.exe submit sample/main.txt --response sample/response.txt --privacy all --view pending --out all-review.html
~~~

- `--privacy main` 只给主稿增加文件隐私检查，适合允许回复信署名的情形。`--privacy all` 额外检查每一份附件。省略该参数时保留原有范围，`submit` 仍检查主稿正文身份线索。该选项仅适用于 `package` 和 `submit`。
- TXT 受检文字和 DOCX 可见正文检查常见邮箱、带标识的 ORCID、署名和单位。遇到可识别的参考文献标题时停止正文身份检查。DOCX 另查常规作者属性、批注与人员记录、显式隐藏文字、页眉页脚、邮件链接和部分域。
- 清单仅列出文件角色、编号和线索类型。损坏或超出范围的部件可使结果变为未核验，退出码为 2。修复后请重新运行。未检出线索不能证明已完全匿名。
- 在投稿演练包的 `05-隐私复查` 中，搭配同一份 `named-reply.txt` 比较 `before.docx` 和 `after.docx`，再将检查范围从 `main` 切到 `all`。

### 只导出协作待办

~~~powershell
./ManuGuide.Cli.exe submit sample/main.txt --journal sample/journal.json --captions sample/captions.txt --supplement sample/support.txt --response sample/response.txt --view pending --out handoff.html
~~~

`submit` 和 `package` 搭配 `--out` 可指定 `--view pending`，包含全部未核验和待确认项，沿用完整清单的编号。默认值 `--view full` 包含范围说明。视图不改变核验范围、退出码或控制台摘要。SDK 对应 `PackageResult.ToPendingHtml()` 和 `ToHtml()`。报告反映核验时的快照。需要确认改稿时请重新调用检查接口。

程序会校验输入内容，防止把大小和时间相同的替换文件当成原材料。复验按文件依次进行，请先保存并暂停编辑。原文、路径和本地文件摘要不会写进交稿清单。

### 设置修回材料和稿件条件

把以下内容写入方案的 RuleScript 字符串，或在 Word 的投稿要求表单选择后导出 JSON。示例以显式待确认开始。

~~~text
article research
study humans unknown
study data yes
file captions 1 1
file supplement 0 4
file response 1 1
checks configured
~~~

- article 支持 research、review、case_report、clinical_trial 和 other。病例报告会提醒发表同意，临床试验会提醒注册。文章类型不能自动推断其他研究条件。
- study 的键为 humans、animals、clinical、publication 或 data。yes 代表需要检查，no 表示本方案认为不适用，unknown 代表需另行确认。是否适用由作者明确选择。条件随方案保存，分享前请复核。
- file 后跟 captions、supplement 或 response 以及最少、最多份数。每个角色各一行，两项均在 0 至 19 之间，最少份数合计不超过 19。主稿始终为一份。0 0 表示不接受此类附件。
- 旧方案无需改写。含上述新指令的文件即使仍采用 v2 或 v3 结构，也需要 3.7 及以上。
- SDK 新增 ManuscriptAudit.CheckSubmission，返回 PackageResult。CheckProfile 的 Compared 指明是否完成新旧对照。AddedReviews、ContinuingReviews、NoLongerTriggered、OutsideScope、Indeterminate 分别表示新增、持续、不再触发、移出范围、不可判定。移出范围不等于已修复。对照只用于辅助决策。

## 预检规范与对照试跑

先单独验证规范，再加样稿。以下前两条可用随包样例运行。第三条的 current.json 换成另一个已导出的期刊方案。请为每次报告使用新文件名。

~~~powershell
./ManuGuide.Cli.exe profile sample/journal.json
./ManuGuide.Cli.exe profile sample/journal.json --sample sample/main.txt --out preview.html
./ManuGuide.Cli.exe profile sample/journal.json --sample sample/main.txt --compare current.json --out compare.html
~~~

- 支持本地 JSON v1、v2、v3。文件格式与所需的 3.x 功能分开判断。例如 v2 脚本含篇幅范围指令仍需 3.4+。停用脚本有语法问题时保留停用状态，报告行号。重叠匹配不一定属于同条件冲突。
- 样稿支持本机 UTF-8 TXT 或 DOCX 的可见主文档文字，最多 50,000 个 UTF-16 单元。检测到未决修订会提示核对。正文不完整时不对残缺样稿推断缺失声明。
- 对照方案只提供参考统计。退出码由目标规范和样稿决定。0 表示所选检查没有待办，1 表示有预检提示或待确认项，2 表示覆盖不完整，3 表示参数、输入或执行失败，130 表示取消。未提供样稿时只预检规范。
- 结果不列路径、正文、规则原词或自定义章节名。只检查启用的文字规则和显式配置的要求。对照试跑不检查字体是否安装，不执行实际排版或修复。未列出的问题仍须在完整稿件中复核。

.NET 调用方可使用 ManuscriptAudit.CheckProfile(journalPath, samplePath, currentJournalPath, cancellationToken)。返回的 ProfileInspection 区分 TrialPerformed、WarningCount、ReviewCount 和 UnknownCount。报告复用同一份结果。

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

text 统计纯文字待办与未决修订提醒。正文分支不确定时跳过依赖完整文字的检查，返回 2。HTML 中会额外列出未连接 Word 的限制，因此总计可能多一条未核验。该命令默认使用双盲输出。--journal 接收从插件导出的期刊 JSON，应用已启用脚本中的章节、摘要、声明、正文和引文要求。离线模式不执行术语替换、字体检查或自动修复。

两个命令都检查常见交叉引用错误、草稿标记和模板提示语。text 将交稿残留单独列为 text.readiness 组。package 按文件列出问题和段号。可选参数 --journal 在 package 中启用期刊手工与脚本用词核对，按规则标出文件角色、次数和问题段，并列出推荐写法的对照文件。报告不输出规则原词。略过可识别的文献列表，正斜体仍需在 Word 核对。纯字形方案没有文字要求时，状态为未核验。省略 --journal 可关闭用词检查。交稿残留每份最多检查 5 万处候选，用词规则全组合计最多 50 万次候选比较。超过上限时应分组处理。

package 使用一份主稿和可选的独立图注、补充材料、回复信，附件参数可重复。主图、补图、主表、补表分开核对。回复信仅辅助核对引用目标。标题比较限于显式 Title、Manuscript title、论文标题或稿件标题标签。只接受本机 DOCX 和 UTF-8 TXT。支持数字 1 至 9999 和最多 100 项的连续范围。合计最多 20 份文件、800 万字符，每份最多 200 万字符。DOCX 上限 64 MiB。对未解析的域、不支持的修订、含糊图注和不可读文件会提示范围受限或终止。

正文分析仅读取 Word 主文档保存的文字。域结果不会更新，排版、样式继承、公式、图像、页眉页脚、脚注、文本框、修订及文件属性请在 Word 中复核。工具不会证明图像真实存在、文献真实可靠、稿件完全匿名或符合目标期刊全部要求。分享报告之前仍应检查内容。

## 3.5 文档范围和图表

DOCX 摘要列出主文档段落、表格、表内段落、题注样式以及带显式语言标记的可见文字片段。包含空段，嵌套表格分别计数。只统计文件内可直接识别的标记。继承样式、自动语种、实际图片和版面仍须人工核对。TXT 与直接传入文字的结构值为空，不折算成零。Word 实时窗口使用 Word 自己的段落和表格数，嵌套表格及单元格分段的口径可能不同。

可识别的行内修订按最终文字读取，保留插入和移入，排除删除及移出。检测到修订标记时仍提示复核。影响段落边界的修订及缺失域结果不能据此判定。只返回文字的 PackageReader.ReadText 在需要范围说明时仍拒绝读取。请用 ManuscriptAudit.CheckFile 或 CheckPackage 获取 Evidence。返回的统计对象不包含正文或路径，缺失字段为 null。

多文件清单区分主图、补图和表格。支持 Figs. 1(a–c), 2(b) and 3d 及中文全角编号。父图编号用于核对，不推断子面板齐全。Extended Data 等无法确认的独立编号需人工复核。导出的 HTML 依次列出未核验、待确认和说明，与 Word 窗口筛选前的序号一致。清单可离线浏览和打印。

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

`ManuscriptAudit.CheckPackage(files, journalPath, token, PackagePrivacyScope.Main)` 和 `ManuscriptAudit.CheckSubmission(files, journalPath, token, PackagePrivacyScope.All)` 接受可选范围。原有三参数重载使用 `None`。结果的 `PrivacyScope` 记录本次选项，需同时检查 `UnknownCount` 和 `ReviewCount`。

原有 PackageAudit.Run(files, token) 继续可用。直接调用 PackageAudit.Run(files, journal, acronymExceptions, token) 可传入由逗号、分号或空白分隔的缩写例外，不区分大小写。直接传入方案对象可使用 PackageAudit.Run(files, journal, token)。已有纯文本可以使用 ManuscriptAudit.CheckText。核验编号见 TextCheckIds，末尾实例顺序只在同一规范中有意义。库的文字分析方法不访问 Word 或全局插件设置。PackageReader.ReadText 仅返回提取的正文，调用者须自行保护内容。

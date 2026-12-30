<div align="center">

# ManuGuide

**面向中英文科技论文的 Word 排版、格式与学术语言审查插件**
*Microsoft Word add-in for manuscript formatting, style diagnostics, bilingual academic writing checks, and controlled one-click correction.*

![Type](https://img.shields.io/badge/type-Word%20Add--in-blue?style=flat-square)
![Platform](https://img.shields.io/badge/platform-Windows%20%2B%20Word-green?style=flat-square)
![Language](https://img.shields.io/badge/language-C%23%20%2B%20VSTO-blueviolet?style=flat-square)
![Architecture](https://img.shields.io/badge/architecture-modular%20scanner-purple?style=flat-square)
![License](https://img.shields.io/badge/license-MIT-yellow?style=flat-square)

Part of **ResearchFlow Lab** — a local-first research productivity ecosystem for literature, manuscripts, data, and scientific visualization.

</div>

---

[下载 Word 安装包 4.0.0](https://github.com/groele/ManuGuide/releases/download/v4.0.0/ManuscriptGuide_Setup_v4.0.0.exe) · [发行说明与校验值](RELEASE_NOTES_v4.0.0.md) · [构建与安装](Manuscript%20guide/README.md)

## 4.0.0 · 稿件备份、逐项校对与选区恢复

- **移动稿件**　跨盘移动后，在「恢复时间线」点「按原路径查找…」和「检查与接续」。原磁盘需在线，原路径应已无文件。卷标识不符或无法核实时会暂停接续。
- **恢复选区**　打开已保存的本地普通 DOCX，关闭修订，在同一正文段落内选中文字。打开当前稿件的 Git 版本比较，点「恢复选区…」。核对来源段落后，插件会先建立恢复点，再用该段的纯文本替换选区。按 Ctrl+Z 可一次撤销。
- **批量校对**　「逐项预览」列表有至少 30 项时可查找原文、建议和跳过原因。聚焦可修改的行后按空格切换勾选。同一轮扫描内切换筛选会保留选择。查找只筛选预览，执行前请核对主按钮上的修复总数。
- **独立窗格**　窄屏和浮动窗格可用 Shift 加滚轮横向浏览。关键词和设置窗格获得焦点时可用 Ctrl+F 定位搜索框。

### 智能备份与操作恢复点

两个项目都使用 Manuscript.docx 时，侧栏以「项目名 · 稿名 [短编号]」区分。点击「备份位置」右侧的目录名即可进入本稿的专属文件夹。若目录尚未建立，请先点「保存副本」。详见[稿件识别与旧版兼容](Manuscript%20guide/README.md#每篇稿件的专属目录)。

本地 DOCX 可在「备份与设置」选择智能检查或固定间隔。每次成功生成定时副本后，按最近 10 份或分级保留 30 天轮换，固定项另行保留。已关联的本地稿件在同盘移动、改名后可找回历史。批量修复、应用选区排版和恢复为新稿前可自动保留一份副本，打开「查看恢复点」即可比较和恢复。

「修复与清理」可以复用常用规则方案。「稿件版本」并排比较时，可以复制其中一段，或将该段纯文本另存为新文档。各模块分别记住侧边栏宽度。

[备份操作说明](Manuscript%20guide/README.md#本稿定时备份) · [4.0 开发与验收记录](ROADMAP_v4.0.md)

## 3.10.0 · Word 独立窗格与恢复时间线

从 ManuCheck 功能区各组右下角直接打开对应侧栏。在校对结果中点「选规则」，按规则查看示例和可修复处数，勾选后一次应用。当前选区和筛选条件仍然有效，重叠建议留给人工复核。

在「备份与设置」为本稿开启定时备份。打开「恢复时间线」，可以固定并命名重要版本、比较未保存的编辑、恢复为新文件或管理本稿占用的空间。格式和图片差异可单独查看。

[Word 安装包](https://github.com/groele/ManuGuide/releases/download/v3.10.0/ManuscriptGuide_Setup_v3.10.0.exe) · [发行说明](RELEASE_NOTES_v3.10.0.md) · [SHA-256](https://github.com/groele/ManuGuide/releases/download/v3.10.0/SHA256SUMS.txt) · 离线工具、模板与投稿示例沿用 3.9.0。

## 3.9.0 · 投稿文件隐私复查

匿名主稿与署名回复信可以放在同一组材料里核对。在 Word 的「多文件核对」下方选择「隐私复查 · 仅主稿」。如果期刊要求所有附件匿名，改选「全部文件」并重新核对。默认关闭这项附加检查。

- 主稿与附件可检查常见邮箱、ORCID、署名与单位线索。DOCX 还检查常规作者属性、批注、批注作者记录、显式隐藏文字及页眉页脚。检查不会改动文件。
- 清单用「主稿 #1」「回复信 #2」等标记来源。无法读全的部件标为「未核验」。工具不会自动清理作者信息，零待办不能证明稿件已匿名。
- 离线工具的 `package` 和 `submit` 支持 `--privacy main` 或 `--privacy all`。解压投稿演练包，打开「使用说明.html」的第 5 项，可用同一封回复信对照两个范围。

### 定稿复核与待办交接

- **确认改过哪份材料**　在「多文件核对」中保留同一组文件，保存改稿后点击「重新核对」。窗口会标出变动的角色和编号，分别列出待确认、未核验的前后数量。
- **只发待办**　点击「导出清单」，在保存类型中选「仅列待办」。未核验项和待确认项沿用完整清单的编号。导出前会逐份复验内容，文件被替换时先展示新结果。离线也可使用 `--view pending`。
- **复核声明和方案差异**　关注空的数据链接、未完成的声明、相互矛盾的文字。用同一段样稿比较方案时，可分辨篇幅上限放宽、收紧和统计范围改变。

### 投稿准备与团队复核

- 为修回稿设置图注、补充材料和回复信的必需份数，识别缺件、重复和角色冲突。离线工具可用 submit 一次核对主文与附件。
- 根据作者选择核对人体伦理、参与同意、动物伦理、数据可用性、发表同意和注册线索。未确认的条件单独列出。软件不验证声明的真实性。
- 在导入或恢复规范之前，用同一段样稿比较新旧规则。复核页区分新增、持续、不再触发、范围变化和证据不足。继续支持 v1 至 v3 的期刊 JSON。
- 可从 3.8.0 直接升级。请备份设置并退出 Word 后升级。安装器使用自签名证书。

### 试用期刊规范

- 收到期刊 JSON 后，在导入预览查看格式版本、兼容范围、停用脚本、重复规则与目标冲突。恢复历史版本也能先试跑。
- 打开「样稿试跑」，粘贴可见正文并按 Ctrl+Enter。对照当前方案和副本的统计，按段号和脚本行号复核。更改文字后需重新运行。导入只创建未启用的副本。
- 批量核验可用 [离线 profile 命令](Core/README.md)。核对图表时，区分分图编号与相邻实验量值，例如 Fig. 1, 5 to 10 mT。

### 投稿文件核验

- 选错文件角色时直接在列表更正。按 Ctrl+1 将选中文件设为主稿，已有主稿会与它交换角色。Ctrl+F 筛选结果，Ctrl+H 展开仅在本机使用的提示。
- 同一行混用分图、全角标点和重复图号时，按父图核对。例如 Figs. 1(a–c), 2(b) and 3d 对应图 1、2、3。无法确认的范围明确提示复核。
- Word 显示主文档段落和表格数。已保存的 DOCX 可查看表内段落、题注样式、直接语种标记与修订痕迹，纯文本不推测结构。导出清单按未核验、待确认和说明排序，匹配筛选前的条目编号。

[Word 工作流](Manuscript%20guide/README.md) · [离线命令及结果说明](Core/README.md)。

## 下载与核对示例

[Windows 安装包 4.0.0](https://github.com/groele/ManuGuide/releases/download/v4.0.0/ManuscriptGuide_Setup_v4.0.0.exe) · [安装包校验值](https://github.com/groele/ManuGuide/releases/download/v4.0.0/SHA256SUMS.txt)

[独立工具](https://github.com/groele/ManuGuide/releases/download/v3.9.0/ManuGuide-Offline-v3.9.0.zip) · [六种稿件模板与示例](https://github.com/groele/ManuGuide/releases/download/v3.9.0/ManuGuide-Templates-v3.9.0.zip) · [投稿演练与自测](https://github.com/groele/ManuGuide/releases/download/v3.9.0/ManuGuide-Submission-Examples-v3.9.0.zip) · [3.9.0 工具与示例校验值](https://github.com/groele/ManuGuide/releases/download/v3.9.0/SHA256SUMS.txt)

可以按期刊要求排除方法章节、计入独立图表注，可保存规范来源、版本与维护日期，并在主稿、图注及补充材料之间核对缩写释义差异。见 [Word 操作说明与统计范围](Manuscript%20guide/README.md) 和 [离线工具兼容约定](Core/README.md)。使用新脚本或 v3 期刊文件前请先备份配置。

## 面板与主题

在 Word 中打开 **ManuCheck → 备份与设置组右下角 → 面板外观**，也可以从侧栏顶部进入「设置」。默认跟随 Word 的 Office 主题，支持白色、彩色、深灰色和黑色。选择「使用系统设置」或无法读取 Office 主题时回退到 Windows 应用颜色模式。窗格可见时约每两秒检查一次，文档页面颜色独立。手动选择「浅色」或「深色」会立即同步到本次 Word 会话的其他插件窗格，完全退出 Word 后恢复默认。Windows 高对比度优先。选择外观不会修改 Word 主题、系统设置或文稿标记色。

校对首页把全文检测与检查选区放在最上方，接下来是投稿前检查、稿件版本、比较文件和期刊规范。主按钮、输入框和键盘焦点有独立的视觉提示。版本对照、同步、多文件核对、期刊版本和术语统计等窗口打开时沿用当前配色。

在「全文校对」「稿件调整」「文字规范」「科学排版」「检索与定位」「修复与清理」「备份与设置」任一分组，点击右下角小箭头即可进入相应页面。键盘用户可按 Alt，跟随 Word 提示进入 ManuCheck，再按 3 至 9 选择分组。详见[分组入口与主题说明](Manuscript%20guide/README.md)。

## 稿件工具与版本对照

点击功能区右下角的小箭头展开本组侧栏。首页保留全文检测、投稿核验、版本与期刊入口，专项检查按用途分开。在「检索与定位」统计术语和大小写变体，在「修复与清理」先预览选区内的空格问题。可以把适用的大小写和缩写建议加入排除词草稿，保存后才会对所有稿件生效。

交互参考 [Word Frequency](https://github.com/mts7/obsidian-word-frequency) 的按频次筛选、[Code Spell Checker](https://github.com/streetsidesoftware/vscode-spell-checker) 的建议词典入口与 [Text Format](https://github.com/Benature/obsidian-text-format) 的选区整理。上述功能均在 ManuGuide 内独立实现，不需要安装这些插件。

校对首页可直接点「比较文件」。按 Ctrl+F 搜索两栏文字，F3 与 Shift+F3 跳转，交换左右会同步更新段号与增删方向。在版本窗口可用说明、日期和节点编号组合检索全部本机历史。投稿核验按状态筛选后，按 Ctrl+F8 跳到下一条未看的问题。

在 **ManuCheck → 校对 → 稿件版本** 点「比较两个文件」，依次选择左右两份 DOCX。也可以选两个历史节点，或将节点和当前已保存稿并排比较。按 F7 或 Shift+F7 切换改动，勾选「只看改动」收起相同段落。检测到常用字体、段落属性或正文嵌入图片的变化时，可切换「格式」「图片」查看详情。

在 **ManuCheck → 备份与设置 → 恢复时间线** 可为本稿的备份命名、写备注、固定重要副本、与未保存的编辑比较，或按需清理。详见[恢复时间线](Manuscript%20guide/README.md#恢复时间线)。

接收后可用「另存并接续」保留截至所选节点的本机历史，新副本默认离线。上传和接收前检查可达历史中的稿件及包内关系。完整历史包含批注、修订与原文，请先确认云端目标为私有。

## 3.2.0 · 稿件版本与手动同步

在 **ManuCheck → 校对 → 稿件版本** 保存本机 DOCX 节点、逐段比较正文、恢复完整副本。版本功能需要 Git for Windows 或 WinGet MinGit。校对与排版不依赖 Git。

默认离线。可手动选择自己有权限的私有 HTTPS Git 仓库，或 OneDrive 等网盘的本地目录。先预览双方历史，再确认上传或接收。**完整历史包含原文、修订和批注，请勿将稿件同步到这个公开源码仓库。**

[版本说明与安装](RELEASE_NOTES_v3.9.0.md) · [中文操作指南](Manuscript%20guide/README.md) · [校验值](https://github.com/groele/ManuGuide/releases/download/v3.9.0/SHA256SUMS.txt)

## 投稿核验改进

新增“交稿残留”分组，检查交叉引用错误、草稿标记与未填模板。正文统计给出起止分段。多文件核对可以使用当前期刊或临时选择的 JSON，核对手稿、图注、补充材料和回复信的术语、大小写和表述。导出时隐藏规则写法。

[使用说明](Manuscript%20guide/README.md) · [独立工具与示例](Core/README.md) · [上一公开版本](RELEASE_NOTES_v3.8.0.md)

## 本机稿件核验

| 场景 | 入口 | 可用操作 |
|---|---|---|
| 编辑中的稿件 | Word → ManuCheck → 全文校对组右下角 | 检查主稿、定位、修复、撤销与复核 |
| 多个交稿文件 | 投稿核验 → 多文件核对 | 对照主稿、图注、补充材料及回复信，核查图表编号和标题 |
| 规范版本对照 | 期刊规范 → 管理 → 版本 | 保留已保存的方案，按版本比较，恢复为未启用副本 |
| 无 Word 的 Windows 环境 | [离线工具与 C# API](Core/README.md) | 分析已保存的 DOCX 和 UTF-8 文本，生成本地报告 |

[下载 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.0.0/ManuscriptGuide_Setup_v4.0.0.exe) · [下载独立工具及示例](https://github.com/groele/ManuGuide/releases/download/v3.9.0/ManuGuide-Offline-v3.9.0.zip) · [升级与验证](RELEASE_NOTES_v4.0.0.md)

安装包和独立工具使用自签名证书，Windows 可能提示未知发布者。请在发行页核对 SHA-256。外部导入和版本恢复会清除修复权限，请先预览再授权。已有本机配置会保留。

## 使用流程

投稿核验可展开「检查范围」查看模块状态和可选检查的未启用原因。期刊方案可分别限制正文英文词数和汉字数。[查看设置与计数范围](Manuscript%20guide/README.md)。在「投稿核验」中点「逐项核对」或按 Ctrl+F，可按分组、关键词、状态筛选待办，临时记录核看进度。清单可离线筛选，打印包含全部项目。

在「校对 → 期刊规范 → 管理 → 新建」中，选择六类稿件模板或空白方案，保存并启用。在「规则脚本 → 章节与引文…」中可以修改标题、别名和顺序，选择编号制、作者年份制或人工核对。参阅[模板与脚本示例](Manuscript%20guide/README.md)。

同一文档执行「重新核验」后，点「查看变化」可核对最近一次核验项变化。未列出的项目仍需人工确认。在「校对 → 期刊规范 → 管理 → 规则脚本 → 投稿要求」里可设置摘要字数上限、关键词范围和声明要求。写入后启用脚本、保存，再启用所在期刊。投稿核验还支持可选的双盲身份线索检查和离线重复 DOI 核对。清单导出前会复查稿件，若结果有变会先刷新供确认。

从「校对 → 投稿前检查 → 核验」读取 Word 主文档的保存和审阅状态、标记书签及外链对象，核对摘要、常见声明和编号式引文。可筛选待办、定位原文、导出离线清单，再从「全文校对」或「图表与交稿」处理建议。修改后请重新核验。未能判读的部分会注明覆盖范围。

在「校对 → 期刊规范 → 管理 → 规则脚本」可以用词表生成术语、正斜体、大小写或整句替换建议。预览后再启用和保存。新导入脚本默认只提示。

ManuCheck 功能区的七个分组均带有 Word 原生的右下角小箭头。点击箭头进入本组工具，保留筛选和草稿。任务运行时显示当前进度。「校对结果」按钮仍可回到建议列表或首页。

快速切换专项时，只有最近发起的检查会接管结果页。内置规则可按名称、用途和编号检索，切换角标输出方式后点击“保存设置”统一生效。切换文档、关闭文档或修改有效检查规则会撤销过期结果的写入权限。设置文件发生外部改写时，面板会提示重新加载。

在「校对 → 期刊规范 → 管理」中，可组合期刊专属的表述、大小写、斜体或正体规则，以及多套正文、标题和图注版式。可从 Word 选区取词或取样。新规则默认只提示，排版需预览再应用。构建和安装本地版本请参阅[使用说明](Manuscript%20guide/README.md)。

退出 Word 后运行安装程序。重新打开 Word，在 **ManuCheck → 全文校对组右下角 → 校对** 首页下方核对安装版本和加载来源。如果显示开发目录，可点“复制版本信息”检查实际加载位置。

The installer and VSTO manifests use a self-signed certificate. Check the release notes for the SHA-256 checksum, signing identity and installation requirements.

## 01. Overview

**ManuGuide** is a Microsoft Word add-in for scientific manuscript checking. It detects formatting, punctuation, capitalization, spacing, data-value expression, italicization, subscript/superscript, and academic wording issues, with special attention to Chinese-English mixed scientific writing.

**ManuGuide** 是一个面向科技论文写作的 Word 插件，目标是把论文排版规范、学术表达规范和可审计的一键修复流程整合进 Word 侧边栏。它特别适合中英文混排论文、材料/物理/工程类论文、含大量单位、变量、公式、化学式和图表引用的手稿。

---

## 02. Why this project exists

Scientific manuscripts often contain small but repeated formatting issues: wrong dash types, inconsistent figure references, missing spaces between numbers and units, non-italic variables, malformed chemical subscripts, Chinese-English punctuation conflicts, and redundant academic expressions. These issues are tedious to find manually and risky to fix with blind global replacement.

ManuGuide provides a controlled scanner-and-fix workflow inside Word.

核心目标：

- Detect manuscript issues using specialized rule modules.
- Present issues as inspectable cards instead of uncontrolled global replacement.
- Protect equations and formula-like regions from destructive edits.
- Support Chinese-English mixed academic writing conventions.
- Leave an auditable correction trail with undo support.

---

## 03. Key features

| Module | What it does | 中文说明 |
|---|---|---|
| Selection formatting | Sample consistent formatting from a selection, preview the scope and apply in one Word undo record | 选区格式取样、五种可编辑预设、字体与段落排版、一次撤销 |
| Space cleanup | Review extra spaces, optionally keep measurements and figure labels on one line | 检查连空格、标点前空格，按需开启不间断空格 |
| Figures and submission | Flag possible caption, callout and draft-marker problems for manual review | 人工核对图表编号、引用和草稿占位符 |
| Punctuation & Formatting | Detects full-width punctuation misuse, comma spacing, Greek symbol encoding, and equation punctuation | 检查全角标点误用、逗号后空格、希腊字符编码、公式标点等 |
| Capitalization | Checks abbreviation definitions, acronym consistency, and figure/table/citation capitalization | 检查缩写首次定义、大小写一致性、图表引用大小写 |
| Dash & Spacing | Distinguishes hyphen, en-dash, em-dash, compound modifiers, and mixed Chinese-English spacing | 检查连字符、短横线、长破折号、复合修饰语和中英文间距 |
| Data & Values | Normalizes number-unit spacing, ranges, scientific notation, and math symbols | 规范数字-单位间距、范围表达、科学计数法和数学符号 |
| Variables & Italics | Detects variable italicization and upright function conventions | 检查变量斜体、函数正体和学术符号规范 |
| Subscripts & Superscripts | Handles chemical formulas, unit powers, Unicode fallback, and native Word formatting | 检查化学式下标、单位幂次、Unicode/Word 原生上下标 |
| Wording & Grammar | Flags redundant academic phrases and common English expression issues | 标记冗余学术表达和常见英文措辞问题 |
| Protected Ranges | Identifies equation and formula regions to avoid accidental corruption | 自动保护公式和行内公式区域 |
| Task Pane UI | Shows issue cards, before/after suggestions, module stats, accept/ignore actions | 右侧任务栏展示问题卡、修改建议、模块统计和接受/忽略操作 |
| Correction Tracker | Tracks applied fixes and supports undo | 记录已应用修复并支持撤销 |
| Large-document engine | Uses capability-driven snapshots, protected-range partitioning, bounded results, cancellation, and progressive UI | 采用按需快照、保护区分段、有界结果、取消和渐进显示降低长文档卡顿 |

---

## 04. Product philosophy

ManuGuide follows four design principles:

1. **Audit before correction** — every fix should be visible before it changes the manuscript.
2. **Rule modularity** — punctuation, data values, italics, subscripts, and wording should be separate scanners.
3. **Document safety** — formulas, symbols, citations, and protected ranges must not be damaged by automated fixes.
4. **Academic specificity** — rules should target real scientific-writing problems rather than generic grammar correction only.

---

## 05. Architecture

```text
Word Document
    ↓
Ribbon Command / Task Pane Trigger
    ↓
Single-operation Controller (latest request wins)
    ↓
Capability-driven Immutable Snapshot
    ↓
ProtectedRangeIndex + offset-only ScannableRanges
    ↓
Bounded Background Scanner Runtime
├── PunctuationScanner
├── CapitalizationScanner
├── DashSpacingScanner
├── DataValueScanner
├── ItalicsScanner
├── SubscriptScanner
└── WordingGrammarScanner
    ↓
IssueItem Model
    ↓
Virtualized WPF Task Pane + progressive issue batches
    ↓
Accept / Ignore / Fix All
    ↓
Correction Tracker + Protected Range Service
```

---

## 06. Quick start

Requirements:

| Requirement | Version |
|---|---|
| Windows | Required |
| Microsoft Word | 2013 or later recommended |
| Build tools | Visual Studio 2022 with the VSTO workload or the [repository-local build tools](Manuscript%20guide/README.md#方式三在独立构建目录中打包) |
| .NET Framework | Target 4.7.2. Preparing the local tools requires 4.8 and Windows PowerShell 5.1. |
| VSTO Runtime | 4.0 |

Development run:

```bash
git clone https://github.com/groele/ManuGuide.git
cd ManuGuide
```

Then:

1. Open the solution file in Visual Studio 2022.
2. Restore dependencies if required.
3. For signed builds, set MANUGUIDE_SIGNING_THUMBPRINT to a local code-signing certificate thumbprint before opening Visual Studio. Build the project in Debug or Release mode.
4. Build and install the signed per-user EXE to test the installed add-in. Build and Clean leave the Word registration intact. Opt into ManuGuideRegisterDevelopment=true only in a separate development profile.
5. Open a manuscript and run diagnostics from the Ribbon or task pane.

---

## 07. Recommended workflow

```text
Open manuscript → Run scanners → Review issue cards
                → Accept / ignore individual fixes
                → Run controlled Fix All for safe rules
                → Inspect highlighted audit trail
                → Export / save revised manuscript
```

Typical use cases:

- Final formatting check before journal submission.
- Chinese-English mixed manuscript cleanup.
- Unit, range, and scientific notation normalization.
- Equation-safe search, highlight, and correction.
- Repeated manuscript style enforcement across projects.

---

## 08. Project structure

```text
ManuGuide
├── Guideline/
│   ├── 科技论文中横线的使用规范.md
│   ├── 科技论文中斜体的使用规范.md
│   ├── 科技论文中大小写的使用规范.md
│   ├── 科技论文中数据与数值表达规范.md
│   ├── 科技论文中常见写作语病与措辞规范.md
│   ├── 科技论文中中英文标点与混排规范.md
│   └── 科技论文中角标字符与排版上标下标的规范.md
├── Manuscript guide/
    ├── ThisAddIn.cs
    ├── Ribbon1.cs
    ├── Models/
    ├── Scanners/
    ├── Services/
    ├── UI/
    ├── guideline.md
    └── large_document_optimization_design.md
└── Tests/
    └── ManuscriptGuide.RegressionTests/
```

---

## 09. Roadmap

- [x] Capability-driven snapshots and protected-range partition scanning
- [x] Bounded result budgets, conservative document cache, cancellation, and progressive UI
- [x] Release regression benchmark and real Word native-subscript cleanup test
- [ ] Visible-range-first scanning for extremely large Word documents
- [ ] Persistent marker ledger for crash recovery
- [ ] Regex-driven custom rule extension layer
- [ ] User-defined journal style profiles
- [ ] Batch checking across multiple Word documents
- [ ] Exportable diagnostic report
- [ ] Safer auto-fix preview for complex ranges
- [ ] Rule severity levels and per-project whitelist

Large-document implementation details, measured benchmarks, known boundaries, and acceptance commands are documented in [`large_document_optimization_design.md`](Manuscript%20guide/large_document_optimization_design.md).

---

## 10. Privacy and data ownership

ManuGuide runs inside Microsoft Word on the user's local machine. Manuscript content is not uploaded by default. Any future AI-assisted module should be optional, user-configured, and clearly separated from local rule-based diagnostics.

---

## 11. Related projects

- **ResearchFlow Companion** — research workflow operating system
- **PaperPilot Pro** — academic search and publisher-page enhancement
- **ClipNote** — browser-native quick notes and Markdown capture
- **Witec-Matlab** — spectroscopy data analysis workflow
- **Scientific Color Lab** — scientific color and visualization workspace

---

## 12. License

MIT License.

Developed by **Shikun Hou / groele**.

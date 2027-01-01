# ManuGuide 4.5.1

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.5.1/ManuscriptGuide_Setup_v4.5.1.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.5.1/SHA256SUMS.txt)

## 全仓模块化重构、400 行规模管控、去重与自动化卫生防线

本版为工程质量与可维护性升级版本，不改变用户侧核心扫描与写作功能，全面完成两阶段代码规范化、模块拆分、冗余清理与自动化防线加固：

- **单一职责独立文件化与 400 行规模硬约束**　完成全部 4 个 MSBuild 项目（`ManuGuide.Core`、`ManuGuide.Cli`、`Manuscript guide`、`ManuscriptGuide.RegressionTests`）的模块化拆分：生产代码每个 `.cs` 文件仅声明 **1 个顶层类型**，严格遵守 `<TypeName>.cs` / `<TypeName>.<Feature>.cs` 命名与目录-命名空间对齐；全部 **396 个**源码与测试文件（不含 `*.Designer.cs` 与 `AssemblyInfo.cs`）均控制在 **`<= 400` 行**（最大 **394 行**）。
- **版本集中管理与构建/CI 规范化**　新增 [Core/ManuGuideVersion.cs](https://github.com/groele/ManuGuide/blob/v4.5.1/Core/ManuGuideVersion.cs) 集中维护版本号，标准化 4 个项目的 `Properties/AssemblyInfo.cs`，将全部 4 个项目纳入统一解决方案 [Manuscript guide.sln](https://github.com/groele/ManuGuide/blob/v4.5.1/Manuscript%20guide/Manuscript%20guide.sln)，补充 [.editorconfig](https://github.com/groele/ManuGuide/blob/v4.5.1/.editorconfig)，新增 `/p:SkipVstoPackaging=true` 并精简 [.github/workflows/ci.yml](https://github.com/groele/ManuGuide/blob/v4.5.1/.github/workflows/ci.yml)。
- **扫描器、看板与 UI 去重及方法拆分**
  - 拆分并去重 `PunctuationScanner.Equations.cs`（提取 `CheckEquationSpan`）、`DataValueScanner` / `DataValueScanner.Statistics.cs`、`ManuscriptConsistencyScanner.SubfigureChecks.cs`（提取共享 `CollectFigurePanelStates`）及 `ManuscriptInsights`（复用 `ExpandSlotGaps`）；
  - 将 `TaskPaneWPFControl.Batch.cs` 拆分为 `Batch.cs`（81 行）与 `BatchExecution.cs`（389 行），拆分 `TaskPaneWPFControl.FigureBoard.cs` 渲染辅助方法；
  - 将纯无事件样式收敛至 [TaskPaneStyles.xaml](https://github.com/groele/ManuGuide/blob/v4.5.1/Manuscript%20guide/UI/TaskPaneStyles.xaml)（292 行），消除重复内联样式，`TaskPaneWPFControl.xaml` 精简至 **1700 行**。
- **`using` 清理排序与文件卫生标准化**　结合运行时 BCL/WPF、Office15 及 Add-in/Core 符号表精准移除约 **620 条**未使用 `using`，统一去重并按规范排序（`System`/`System.*` → 非 `System` → `using static` → 别名）；全部非 Designer `.cs` 文件统一为 **UTF-8 无 BOM**、**CRLF**、末尾单换行与零行尾空白。
- **自动化代码规范与卫生守护测试**　新增 `CodebaseConventionTests`（4 项：`.csproj` 同步、单类型与命名/命名空间、400 行上限、集中版本同步）与 `CodebaseHygieneTests`（3 项：无重复条目及 XAML 登记、编码/换行/空白、冗余与排序校验），并补充 [docs/ARCHITECTURE.md](https://github.com/groele/ManuGuide/blob/v4.5.1/docs/ARCHITECTURE.md) 架构说明。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，插件 DLL、VSTO 清单与安装包均附有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.5.1.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.5.1.exe).SignerCertificate.Thumbprint
```

```text
8c55c99d2bbb811fbdc245df8709fae96b335dc0c743114ab5f03633c1832081  ManuscriptGuide_Setup_v4.5.1.exe
```

[查看 4.5.1 验收与测试记录](https://github.com/groele/ManuGuide/blob/v4.5.1/docs/QA-v4.5.1.md)

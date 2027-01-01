# ManuGuide 4.5.1 验收记录

## 本版改进内容

1. **全仓模块化与 400 行规模管控**：全部 4 个 MSBuild 项目共 **396 个**源码与测试文件（不含 `*.Designer.cs` 与 `AssemblyInfo.cs`）完成单一职责拆分，生产文件单顶层类型、命名与命名空间对齐，最大文件 **394 行**（`> 400` 行文件数为 **0**）。
2. **集中版本管理与工程规范**：新增 `Core/ManuGuideVersion.cs`、统一 `Properties/AssemblyInfo.cs` 与 4 项目解决方案 `Manuscript guide.sln`、补充 `.editorconfig` 与 `/p:SkipVstoPackaging=true`，精简 `.github/workflows/ci.yml`，新增 `docs/ARCHITECTURE.md`。
3. **去重、方法拆分与样式收敛**：拆分并去重 `PunctuationScanner.Equations.cs`、`DataValueScanner`、`ManuscriptConsistencyScanner.SubfigureChecks.cs`、`ManuscriptInsights`、`TaskPaneWPFControl.BatchExecution.cs`、`TaskPaneWPFControl.FigureBoard.cs`，收敛纯样式至 `TaskPaneStyles.xaml`（`TaskPaneWPFControl.xaml` 精简至 1700 行）。
4. **`using` 与文件卫生标准化**：移除约 620 条未使用 `using` 并统一规范排序，非 Designer `.cs` 文件全部统一为 UTF-8 无 BOM、CRLF、单换行结尾与零行尾空白。
5. **自动化防线**：新增 `CodebaseConventionTests`（4 项）与 `CodebaseHygieneTests`（3 项），纳入 `--remediation` 常态回归。

## 编译与签名验证

- **编译目标**：使用仓库本地 `obj/OfficeBuild` 私有工具链与 .NET Framework 4 `csc.exe` 零错误完成全部目标构建：
  - `Manuscript guide.dll`（`4.5.1.0`，无签名 CI 构建 `/p:SkipVstoPackaging=true` 零错误零警告；正式打包在 VSTO 清单哈希生成前完成 Authenticode SHA-256 签名）
  - `ManuGuide.Core.dll`（`4.5.1.0`）
  - `ManuGuide.Cli.exe`（`4.5.1.0`）
  - `ManuscriptGuide.RegressionTests.exe`（复制并按 SHA-256 校验本次已签名 DLL）
  - `ManuscriptGuide_Setup_v4.5.1.exe`（`4.5.1.0`，`716960` 字节，附带 `CN=DigiCert SHA256 RSA4096 Timestamp Responder 2026 1` RFC 3161 SHA-256 时间戳）
- **发布包校验**：独立验证两份 VSTO 清单签名、版本号及所有载荷摘要均通过；原生 `WinVerifyTrust` 返回预期 `CERT_E_UNTRUSTEDROOT (0x800B0109)`，签名指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。
- **安装包 SHA-256**：`8c55c99d2bbb811fbdc245df8709fae96b335dc0c743114ab5f03633c1832081`

## 自动化测试记录

以下测试均在本次发布的已签名 `4.5.1.0` 产物上执行并通过（合计 **411 / 411 PASS**）：

| 测试组 | 通过 | 失败 |
| --- | --- | --- |
| remediation（含 18 项功能回归 + 4 项 `CodebaseConventionTests` + 3 项 `CodebaseHygieneTests`） | 25 | 0 |
| backup（含崩溃孤立锁自愈与原子备份） | 38 | 0 |
| workspace（含全部既有 WPF 面板、规则计数、图表看板与批量预览性能测试） | 84 | 0 |
| journal-workflow（期刊规范、隐私、交稿包、配置与设置） | 236 | 0 |
| 命令行离线工具（`Tests/test_cli.py`） | 14 | 0 |
| 安装、修复、故障回滚和卸载（`Tests/Test-SetupUpgrade.ps1`） | 14 | 0 |

## 验证边界

- 安装器测试在隔离目录与独立临时注册表根下执行，未覆盖用户本机 Word 加载项配置或修改系统信任列表。
- 依赖交互式桌面 Word COM 进程的 `--word` / `EditingWord` 实机自动化套件及外部 Git 历史套件未在本轮无头构建环境中运行，可在安装桌面版 Word 与 Git 的环境中通过 `Tests\Run-Regression.ps1 -Group Full` 补充复核。

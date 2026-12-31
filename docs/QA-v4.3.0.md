# ManuGuide 4.3.0 验收记录

## 本版新增功能

1. **6 组图表系列扩展识别**（[ManuscriptConsistencyScanner.cs](../Manuscript%20guide/Scanners/ManuscriptConsistencyScanner.cs)、[ManuscriptInsights.cs](../Manuscript%20guide/Services/ManuscriptInsights.cs)）：支持英文 `Supplementary`/`Supplemental`/`Supp.`/`Supporting`/`Supporting Information`/`SI`/`Extended Data`/`Appendix`/`Fig. S-1` 及中文 `补充`/`支撑材料`/`支持信息`/`附录`/`附`。
2. **`consistency.citation_sequence_gap`（正文图表引用漏号）**：检查从 `1` 开始的连续引用序列是否存在跳号遗漏（主图、支撑/补充材料、Extended Data 均独立核对）。
3. **`consistency.subfigure_sequence`（子图编号遗漏与漏引）**：识别主图/支撑材料图中的子图引用及图注子图定义，覆盖图注内部跳号、正文子图跳号、图注未引子图及正文引用图注不存在的子图；整体引用 `Fig. 1` 不误报。

同步更新 [ManuscriptPaneTests.cs](../Tests/ManuscriptGuide.RegressionTests/ManuscriptPaneTests.cs) 规则默认数断言（`15→17`、默认启用 `13→15`）。

## 编译与签名验证

- **编译目标**：使用仓库本地 `obj/OfficeBuild` 私有工具链与 .NET Framework 4 `csc.exe` 零错误完成全部 5 个目标构建：
  - `Manuscript guide.dll`（`4.3.0.0`，在 VSTO 清单哈希生成前完成 Authenticode SHA-256 签名与 DigiCert 时间戳）
  - `ManuGuide.Core.dll`（`4.3.0.0`）
  - `ManuGuide.Cli.exe`（`4.3.0.0`）
  - `ManuscriptGuide.RegressionTests.exe`（复制并按 SHA-256 校验本次已签名 DLL）
  - `ManuscriptGuide_Setup_v4.3.0.exe`（`4.3.0.0`，附带 `CN=DigiCert SHA256 RSA4096 Timestamp Responder 2026 1` RFC 3161 SHA-256 时间戳）
- **发布包校验**：独立验证两份 VSTO 清单签名、版本号及所有载荷摘要均通过；原生 `WinVerifyTrust` 返回预期 `CERT_E_UNTRUSTEDROOT (0x800B0109)`，签名指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。
- **安装包 SHA-256**：`cb90c02f74eb9dcc9e3244adf33d832111797a50e0d69d154fcf2c459d57e451`

## 自动化测试记录

以下测试均在本次发布的已签名 `4.3.0.0` 产物上执行并通过：

| 测试组 | 通过 | 失败 |
| --- | --- | --- |
| remediation（6 批次修复 + 文献保护 + 本稿忽略 + 内部一致性 + 支撑材料/子图防遗漏） | 13 | 0 |
| backup（含崩溃孤立锁自愈与原子备份） | 38 | 0 |
| workspace（含 WPF 面板、扫描器、一致性与图表清单回归） | 72 | 0 |
| journal-workflow（期刊规范、隐私、交稿包、配置与设置） | 236 | 0 |
| 命令行离线工具（`Tests/test_cli.py`） | 14 | 0 |
| 安装、修复、故障回滚和卸载（`Tests/Test-SetupUpgrade.ps1`） | 14 | 0 |

## 验证边界

- 安装器测试在隔离目录与独立临时注册表根下执行，未覆盖用户本机 Word 加载项配置或修改系统信任列表。
- 依赖交互式桌面 Word COM 进程的 `--word` / `EditingWord` 实机自动化套件及外部 Git 历史套件未在本轮无头构建环境中运行，可在安装桌面版 Word 与 Git 的环境中通过 `Tests\Run-Regression.ps1 -Group Full` 补充复核。

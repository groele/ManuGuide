# ManuGuide 4.4.0 验收记录

## 本版新增功能

1. **纯文本子图快照接口**（[ManuscriptConsistencyScanner.cs](../Manuscript%20guide/Scanners/ManuscriptConsistencyScanner.cs)）：新增 `PanelStatus`、`SubfigurePanelEntry`、`SubfigureOverview` 与 `ReadSubfigureOverviews`。
2. **6 系列图表看板数据模型**（[ManuscriptInsights.cs](../Manuscript%20guide/Services/ManuscriptInsights.cs)）：新增 `FigureSlot`、`FigureSeriesBoard`、`FigureBoards` 及 `BoardCompleteCount` / `BoardWarningCount` / `BoardMissingCount` / `SubfigureIssueCount` 汇总，并整合正文漏号、首次引用倒序与子图异常至 `Problems`。
3. **「图表与子图看板」侧边栏**（[TaskPaneWPFControl.xaml](../Manuscript%20guide/UI/TaskPaneWPFControl.xaml)、[TaskPaneInsights.cs](../Manuscript%20guide/UI/TaskPaneInsights.cs)）：单行引文格式与核对按钮、KPI 状态卡、可折叠 6 系列胶囊矩阵、自动聚焦详情卡、可点击子图状态胶囊及双向定位；摘要复制包含看板状态。

## 编译与签名验证

- **编译目标**：使用仓库本地 `obj/OfficeBuild` 私有工具链与 .NET Framework 4 `csc.exe` 零错误完成全部 5 个目标构建：
  - `Manuscript guide.dll`（`4.4.0.0`，在 VSTO 清单哈希生成前完成 Authenticode SHA-256 签名与 DigiCert 时间戳）
  - `ManuGuide.Core.dll`（`4.4.0.0`）
  - `ManuGuide.Cli.exe`（`4.4.0.0`）
  - `ManuscriptGuide.RegressionTests.exe`（复制并按 SHA-256 校验本次已签名 DLL）
  - `ManuscriptGuide_Setup_v4.4.0.exe`（`4.4.0.0`，附带 `CN=DigiCert SHA256 RSA4096 Timestamp Responder 2026 1` RFC 3161 SHA-256 时间戳）
- **发布包校验**：独立验证两份 VSTO 清单签名、版本号及所有载荷摘要均通过；原生 `WinVerifyTrust` 返回预期 `CERT_E_UNTRUSTEDROOT (0x800B0109)`，签名指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。
- **安装包 SHA-256**：`2dd6ea7fc5ced337f5945ce349d088c61111dc39adf8f3234a15af9c40a5c7f1`

## 自动化测试记录

以下测试均在本次发布的已签名 `4.4.0.0` 产物上执行并通过：

| 测试组 | 通过 | 失败 |
| --- | --- | --- |
| remediation（含 6 系列图表与子图看板离线 + WPF STA 渲染验证） | 14 | 0 |
| backup（含崩溃孤立锁自愈与原子备份） | 38 | 0 |
| workspace（含全部既有 WPF 面板、图表目录与双向跳转测试） | 73 | 0 |
| journal-workflow（期刊规范、隐私、交稿包、配置与设置） | 236 | 0 |
| 命令行离线工具（`Tests/test_cli.py`） | 14 | 0 |
| 安装、修复、故障回滚和卸载（`Tests/Test-SetupUpgrade.ps1`） | 14 | 0 |

## 验证边界

- 安装器测试在隔离目录与独立临时注册表根下执行，未覆盖用户本机 Word 加载项配置或修改系统信任列表。
- 依赖交互式桌面 Word COM 进程的 `--word` / `EditingWord` 实机自动化套件及外部 Git 历史套件未在本轮无头构建环境中运行，可在安装桌面版 Word 与 Git 的环境中通过 `Tests\Run-Regression.ps1 -Group Full` 补充复核。

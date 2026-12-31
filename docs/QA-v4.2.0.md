# ManuGuide 4.2.0 验收记录

## 本版新增功能

在 `consistency`（「图表与交稿」）模块整合 4 项默认开启、`ManualOnly` 安全只读的全文内部一致性检查：

1. `consistency.citation_first_order`（图表首次引用顺序）
2. `consistency.figure_label_consistency`（图表引用写法一致，自动跳过句首 `Figure`/`Figures` 与题注行）
3. `consistency.unit_variant_consistency`（单位写法全文一致，含单字母 `h`/`s` 空格要求及 XPS 轨道/年代防误报）
4. `consistency.spelling_variant_consistency`（50+ 组学术词汇英美拼写全文一致）

同步更新 [TaskPaneCommands.cs](../Manuscript%20guide/UI/TaskPaneCommands.cs) 首页入口说明与 [ManuscriptPaneTests.cs](../Tests/ManuscriptGuide.RegressionTests/ManuscriptPaneTests.cs) 规则默认数断言（`11→15`、默认启用 `9→13`）。

## 编译与签名验证

- **编译目标**：使用仓库本地 `obj/OfficeBuild` 私有工具链与 .NET Framework 4 `csc.exe` 零错误完成全部 5 个目标构建：
  - `Manuscript guide.dll`（`4.2.0.0`，在 VSTO 清单哈希生成前完成 Authenticode SHA-256 签名与 DigiCert 时间戳）
  - `ManuGuide.Core.dll`（`4.2.0.0`）
  - `ManuGuide.Cli.exe`（`4.2.0.0`）
  - `ManuscriptGuide.RegressionTests.exe`（复制并按 SHA-256 校验本次已签名 DLL）
  - `ManuscriptGuide_Setup_v4.2.0.exe`（`4.2.0.0`，附带 `CN=DigiCert SHA256 RSA4096 Timestamp Responder 2026 1` RFC 3161 SHA-256 时间戳）
- **发布包校验**：独立验证两份 VSTO 清单签名、版本号及所有载荷摘要均通过；原生 `WinVerifyTrust` 返回预期 `CERT_E_UNTRUSTEDROOT (0x800B0109)`，签名指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。
- **安装包 SHA-256**：`a3fdc14bb2a971f274d4806187309be4d79fbdf4c0f99a3e696bfc66f382f412`

## 自动化测试记录

以下测试均在本次发布的已签名 `4.2.0.0` 产物上执行并通过：

| 测试组 | 通过 | 失败 |
| --- | --- | --- |
| remediation（6 批次修复 + 新式文献保护 + 本稿忽略 + 全文内部一致性） | 12 | 0 |
| backup（含崩溃孤立锁自愈与原子备份） | 38 | 0 |
| workspace（含 WPF 面板、扫描器与一致性核心回归） | 71 | 0 |
| journal-workflow（期刊规范、隐私、交稿包、配置与设置） | 236 | 0 |
| 命令行离线工具（`Tests/test_cli.py`） | 14 | 0 |
| 安装、修复、故障回滚和卸载（`Tests/Test-SetupUpgrade.ps1`） | 14 | 0 |

## 验证边界

- 安装器测试在隔离目录与独立临时注册表根下执行，未覆盖用户本机 Word 加载项配置或修改系统信任列表。
- 依赖交互式桌面 Word COM 进程的 `--word` / `EditingWord` 实机自动化套件及外部 Git 历史套件未在本轮无头构建环境中运行，可在安装桌面版 Word 与 Git 的环境中通过 `Tests\Run-Regression.ps1 -Group Full` 补充复核。

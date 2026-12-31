# ManuGuide 4.0.5 验收记录

## 本版重点修复与验证范围

本版本为全面质量与安全加固版本，分 6 个批次完成了扫描器误报修复、Word 写入/快照/保护区与撤销加固、备份锁与跨卷原子写入修复、DOCX 隐私复查盲区补齐、任务窗格异步异常兜底、以及 DLL 预签名/清单时间戳/安装器回滚与 Core/CLI 同步升级，并新增 `AuditRemediationTests` 回归套件（`--remediation`）覆盖全部 6 批改动。

## 编译与签名验证

- **编译目标**：使用仓库本地 `obj/OfficeBuild` 私有工具链与 .NET Framework 4 `csc.exe` 零错误完成全部 5 个目标构建：
  - `Manuscript guide.dll`（`4.0.5.0`，在 VSTO 清单哈希生成前完成 Authenticode SHA-256 签名与 DigiCert 时间戳）
  - `ManuGuide.Core.dll`（`4.0.5.0`）
  - `ManuGuide.Cli.exe`（`4.0.5.0`）
  - `ManuscriptGuide.RegressionTests.exe`（复制并按 SHA-256 校验本次已签名 DLL）
  - `ManuscriptGuide_Setup_v4.0.5.exe`（`4.0.5.0`，附带 `CN=DigiCert SHA256 RSA4096 Timestamp Responder 2026 1` RFC 3161 SHA-256 时间戳）
- **发布包校验**：独立验证两份 VSTO 清单签名、版本号及所有载荷摘要均通过；原生 `WinVerifyTrust` 返回预期 `CERT_E_UNTRUSTEDROOT (0x800B0109)`，签名指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。
- **安装包 SHA-256**：`65fd78c5cd87040517ad4cdffc6c55687ed74c1044dedd786d09e22b5e531788`

## 自动化测试记录

以下测试均在本次发布的已签名 `4.0.5.0` 产物上执行并通过：

| 测试组 | 通过 | 失败 |
| --- | --- | --- |
| remediation（6 批次专项回归） | 9 | 0 |
| backup（含崩溃孤立锁自愈与原子备份） | 38 | 0 |
| workspace（含 WPF 面板与扫描器核心回归） | 68 | 0 |
| journal-workflow（期刊规范、隐私、交稿包、配置与设置） | 236 | 0 |
| 命令行离线工具（`Tests/test_cli.py`） | 14 | 0 |
| 安装、修复、故障回滚和卸载（`Tests/Test-SetupUpgrade.ps1`） | 14 | 0 |

## 验证边界

- 安装器测试在隔离目录与独立临时注册表根下执行，未覆盖用户本机 Word 加载项配置或修改系统信任列表。
- 本轮验收覆盖全部离线扫描、WPF 布局/筛选、期刊交稿包/隐私复查、CLI 离线工具及完整安装器生命周期测试；依赖交互式桌面 Word COM 进程的 `--word` / `EditingWord` 实机自动化套件及外部 Git 历史套件未在本轮无头构建环境中运行，可在安装桌面版 Word 与 Git 的环境中通过 `Tests\Run-Regression.ps1 -Group Full` 补充复核。

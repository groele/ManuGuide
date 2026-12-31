# ManuGuide 4.1.0 验收记录

## 本版新增功能

1. **新式文献插件保护（`ProtectedRangeService`）**：同步与异步保护区构建均新增识别 Mendeley Cite / Zotero / Citation / Bibliography / 锁定及公式类 Content Controls，以及常见文献管理器书签前缀（`ZOTERO_BKM_`、`MENDELEY_`、`EN_CITE`、`CSL_CITATION`、`CSL_BIBLIOGRAPHY` 等），通过纯逻辑分类辅助方法提供离线回归覆盖。
2. **本稿专属持久忽略清单（`ManuscriptIgnoreStore`）**：复用 `BackupIdentity` 将 `(RuleId, OriginalText)` 精确记录在稿件专属恢复元数据目录下的 `ignore-v4.xml` 中（原子写入 + `Flush(true)` + 文件锁 + DTD 禁用安全读取，上限 500 条）；同盘重命名后仍保持关联，不修改原 `.docx`，不污染全局设置。任务窗格建议卡新增「本稿忽略」，结果页新增「清空本稿忽略 (N)」。

## 编译与签名验证

- **编译目标**：使用仓库本地 `obj/OfficeBuild` 私有工具链与 .NET Framework 4 `csc.exe` 零错误完成全部 5 个目标构建：
  - `Manuscript guide.dll`（`4.1.0.0`，在 VSTO 清单哈希生成前完成 Authenticode SHA-256 签名与 DigiCert 时间戳）
  - `ManuGuide.Core.dll`（`4.1.0.0`）
  - `ManuGuide.Cli.exe`（`4.1.0.0`）
  - `ManuscriptGuide.RegressionTests.exe`（复制并按 SHA-256 校验本次已签名 DLL）
  - `ManuscriptGuide_Setup_v4.1.0.exe`（`4.1.0.0`，附带 `CN=DigiCert SHA256 RSA4096 Timestamp Responder 2026 1` RFC 3161 SHA-256 时间戳）
- **发布包校验**：独立验证两份 VSTO 清单签名、版本号及所有载荷摘要均通过；原生 `WinVerifyTrust` 返回预期 `CERT_E_UNTRUSTEDROOT (0x800B0109)`，签名指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。
- **安装包 SHA-256**：`2dbf48fd6b93f18d2b19aea703ef86d2623c631af512ca6115122b6981b715d4`

## 自动化测试记录

以下测试均在本次发布的已签名 `4.1.0.0` 产物上执行并通过：

| 测试组 | 通过 | 失败 |
| --- | --- | --- |
| remediation（6 批次修复 + 新式文献保护 + 本稿忽略专项回归） | 11 | 0 |
| backup（含崩溃孤立锁自愈与原子备份） | 38 | 0 |
| workspace（含 WPF 面板与扫描器核心回归） | 70 | 0 |
| journal-workflow（期刊规范、隐私、交稿包、配置与设置） | 236 | 0 |
| 命令行离线工具（`Tests/test_cli.py`） | 14 | 0 |
| 安装、修复、故障回滚和卸载（`Tests/Test-SetupUpgrade.ps1`） | 14 | 0 |

## 验证边界

- 安装器测试在隔离目录与独立临时注册表根下执行，未覆盖用户本机 Word 加载项配置或修改系统信任列表。
- 依赖交互式桌面 Word COM 进程的 `--word` / `EditingWord` 实机自动化套件及外部 Git 历史套件未在本轮无头构建环境中运行，可在安装桌面版 Word 与 Git 的环境中通过 `Tests\Run-Regression.ps1 -Group Full` 补充复核。

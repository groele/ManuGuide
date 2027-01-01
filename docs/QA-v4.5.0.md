# ManuGuide 4.5.0 验收记录

## 本版新增与完善内容

1. **公式编号闭环与看板**：`consistency.equation_numbering` + `ManuscriptInsights` 中新增 `公式` / `补充公式` 看板系列。
2. **统计显著性、测量精度与形近字符**：新增 `data.statistical_p_value`、`data.plus_minus_precision`、`data.percent_range_consistency`、`data.thousand_separator_consistency`、`punc.degree_prime_homoglyph`。
3. **摘要独立自洽与文献深度核查**：新增共享 `ProtectedRangeService.FindAbstractSpans`、`cap.abstract_acronym_independence`、`consistency.abstract_citation_ban`、`consistency.citation_bracket_format`、`consistency.duplicate_bibliography_entry`。
4. **侧边栏「本稿忽略清单」抽屉**：支持展开查看并单条移除忽略词条。
5. **工程基建**：新增 `.gitattributes` 与 `.github/workflows/ci.yml`（Windows 离线构建与回归 CI）。

## 编译与签名验证

- **编译目标**：使用仓库本地 `obj/OfficeBuild` 私有工具链与 .NET Framework 4 `csc.exe` 零错误完成全部 5 个目标构建：
  - `Manuscript guide.dll`（`4.5.0.0`，在 VSTO 清单哈希生成前完成 Authenticode SHA-256 签名与 DigiCert 时间戳）
  - `ManuGuide.Core.dll`（`4.5.0.0`）
  - `ManuGuide.Cli.exe`（`4.5.0.0`）
  - `ManuscriptGuide.RegressionTests.exe`（复制并按 SHA-256 校验本次已签名 DLL）
  - `ManuscriptGuide_Setup_v4.5.0.exe`（`4.5.0.0`，附带 `CN=DigiCert SHA256 RSA4096 Timestamp Responder 2026 1` RFC 3161 SHA-256 时间戳）
- **发布包校验**：独立验证两份 VSTO 清单签名、版本号及所有载荷摘要均通过；原生 `WinVerifyTrust` 返回预期 `CERT_E_UNTRUSTEDROOT (0x800B0109)`，签名指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。
- **安装包 SHA-256**：`8fb57a55d7bf0a78d7120b87f520c1cf7d557628b2faa748fb71dd7c82f73c73`

## 自动化测试记录

以下测试均在本次发布的已签名 `4.5.0.0` 产物上执行并通过：

| 测试组 | 通过 | 失败 |
| --- | --- | --- |
| remediation（含公式看板、统计/精度/度符号、摘要独立、角标压缩、重复文献与忽略抽屉 WPF 测试） | 18 | 0 |
| backup（含崩溃孤立锁自愈与原子备份） | 38 | 0 |
| workspace（含全部既有 WPF 面板、规则计数与图表看板测试） | 77 | 0 |
| journal-workflow（期刊规范、隐私、交稿包、配置与设置） | 236 | 0 |
| 命令行离线工具（`Tests/test_cli.py`） | 14 | 0 |
| 安装、修复、故障回滚和卸载（`Tests/Test-SetupUpgrade.ps1`） | 14 | 0 |

## 验证边界

- 安装器测试在隔离目录与独立临时注册表根下执行，未覆盖用户本机 Word 加载项配置或修改系统信任列表。
- 依赖交互式桌面 Word COM 进程的 `--word` / `EditingWord` 实机自动化套件及外部 Git 历史套件未在本轮无头构建环境中运行，可在安装桌面版 Word 与 Git 的环境中通过 `Tests\Run-Regression.ps1 -Group Full` 补充复核。

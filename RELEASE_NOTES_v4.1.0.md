# ManuGuide 4.1.0

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.1.0/ManuscriptGuide_Setup_v4.1.0.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.1.0/SHA256SUMS.txt)

## 新式文献插件保护与本稿专属忽略清单

- **新式文献管理器保护**　在原有 Word 域（`Fields`）与公式保护基础上，新增对 **Content Controls**（Mendeley Cite、Zotero、内建引文/参考文献控件、内容锁定控件及公式控件）和文献书签（`ZOTERO_BKM_`、`ZOTERO_TEMP`、`ZOTERO_BIBL`、`MENDELEY_`、`CSL_CITATION`、`CSL_BIBLIOGRAPHY`、`EN_CITE`、`EN_REFLIST`、`REFWORKS_`、`READCUBE_`、`PAPERS_`、`JABREF_`、`CITAVI_`）的同步与异步协同保护，避免批量修改误伤现代文献引用。
- **本稿专属持久忽略清单**　在每条校对建议卡上新增 **「本稿忽略」** 按钮。点击后按 `(RuleId, OriginalText)` 精确保存到该稿件的专属恢复元数据目录（`ignore-v4.xml`），**不修改原 `.docx` 文件，也不污染全局 `settings-v4.json`**。基于 `BackupIdentity`，同盘重命名或移动稿件后依然保留忽略清单；后续扫描自动隐藏匹配建议并在底部状态栏提示隐藏处数。可在结果页顶部的 **「清空本稿忽略 (N)」** 一键恢复检查。
- **离线工具同步**　`ManuGuide.Core` 与 `ManuGuide.Cli` 同步升级至 `4.1.0`。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，插件 DLL、VSTO 清单与安装包均附有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.1.0.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.1.0.exe).SignerCertificate.Thumbprint
```

```text
2dbf48fd6b93f18d2b19aea703ef86d2623c631af512ca6115122b6981b715d4  ManuscriptGuide_Setup_v4.1.0.exe
```

[查看 4.1.0 验收与测试记录](https://github.com/groele/ManuGuide/blob/v4.1.0/docs/QA-v4.1.0.md)

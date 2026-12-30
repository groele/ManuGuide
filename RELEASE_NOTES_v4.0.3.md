# ManuGuide 4.0.3

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.0.3/ManuscriptGuide_Setup_v4.0.3.exe) · [SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.0.3/SHA256SUMS.txt)

## 在 Word 中批量修改

- **分组修复**　校对结果顶部的「批量修复」和功能区「全文修复」先打开预览。相同原文、建议和格式按规则分组。点「仅修复此组」可以一次改完该组正文。多组选好后，点底部固定的「修复所选项」。单条修改后可重新检查原范围，继续处理剩余建议。
- **标题保护**　题名和章节标题默认保留。在「查看标题」中逐处加入后才随所选项处理。仅改变样式也会重新核验。未使用标题样式的稿件建议核对上下文。
- **选区排版**　选择字体、字号或段落参数后自动勾选该项。可直接应用，预览仍可用。若之前勾选过其他项目，可先点「重置」。选区排版可一次撤销，长列表批改按批次撤销。
- **文档统计**　正文、摘要、方法和全文分列。方法排在结论后仍可识别，可切换是否计入正文。术语、图表和引用核对保留现有选区和位置校验。
- **侧栏与备份**　默认宽度随缩放调整，分别记忆各模块宽度。恢复时间线保留当前稿件的筛选、备注和对比目标。退出时清理待执行的保存检查。

[查看批量修复侧栏](https://github.com/groele/ManuGuide/blob/v4.0.3/docs/images/batch-4.0.3.png) · [查看正文统计侧栏](https://github.com/groele/ManuGuide/blob/v4.0.3/docs/images/statistics-4.0.3.png)

## 安装和签名

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。Git 版本管理另需 Git for Windows 或 WinGet MinGit。升级前先保存稿件并退出 Word。首次从 3.x 升级请留存设置和期刊规范，4.x 只使用新版设置、期刊格式和本稿专属备份目录。

**Windows 或 Office 可能提示未知发布者。** 安装包与 VSTO 清单沿用 ManuGuide 自签名证书，安装包附 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会将证书加入系统信任列表。请仅从本项目下载，并在运行前核对文件及签名信息。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。在下载目录执行以下 PowerShell 命令，将校验结果与本页及 SHA256SUMS.txt 对照。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.0.3.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.0.3.exe).SignerCertificate.Thumbprint
```

```text
331daebf6f3c83ff33a9017e204b3168858bc18f8c9328ddac83243834a2ffe3  ManuscriptGuide_Setup_v4.0.3.exe
```

[查看九个功能区的操作说明、退出测试和已知限制](https://github.com/groele/ManuGuide/blob/v4.0.3/docs/QA-v4.0.3.md)

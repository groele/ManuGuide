# ManuGuide 4.4.0

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.4.0/ManuscriptGuide_Setup_v4.4.0.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.4.0/SHA256SUMS.txt)

## 侧边栏升级：「图表与子图看板」

在 v4.3.0 支撑材料与子图防遗漏校验基础上，将「图表与引用」侧边栏升级为直观紧凑的 **图表与子图看板**：

- **顶部单行操作栏 + KPI 状态概览卡**　将「文献引文格式」下拉框与「核对全文」主按钮合并到同一行，释放纵向空间；概览卡集成图题 / 表题 / 正文提及 / 待核对汇总及 3 列语义色 KPI（`编号完整` 绿 / `待核/子图` 橙 / `缺号/重号` 红）。
- **6 系列可折叠编号胶囊看板**　覆盖 `主图`、`主表`、`支撑图`、`支撑表`、`Extended Data 图`、`Extended Data 表`，按实际出现的系列渲染卡片与自适应 `WrapPanel` 编号胶囊，自动补齐断号占位格（如 `2 缺`、`S2 缺`）并标注 `重`、`无注`、`未引`、`倒序`、`子图!`。
- **自动聚焦与子图详情卡**　核对完成后自动选中最高优先级异常编号；点击任意编号胶囊可在看板下方展开详情卡，展示异常摘要、**可点击定位的子图状态胶囊**（`(a)` / `(b)` / `(c) 未引` 等）以及「定位正文」「定位题注」按钮。
- **分类明细与摘要复制**　完整保留 `待核对 / 题注目录 / 文献引用 / 交叉引用` 筛选、分页与双向定位，并将各系列编号看板状态纳入「复制摘要」。
- **离线工具同步**　`ManuGuide.Core` 与 `ManuGuide.Cli` 同步升级至 `4.4.0`。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，插件 DLL、VSTO 清单与安装包均附有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.4.0.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.4.0.exe).SignerCertificate.Thumbprint
```

```text
2dd6ea7fc5ced337f5945ce349d088c61111dc39adf8f3234a15af9c40a5c7f1  ManuscriptGuide_Setup_v4.4.0.exe
```

[查看 4.4.0 验收与测试记录](https://github.com/groele/ManuGuide/blob/v4.4.0/docs/QA-v4.4.0.md)

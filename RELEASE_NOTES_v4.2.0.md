# ManuGuide 4.2.0

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.2.0/ManuscriptGuide_Setup_v4.2.0.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.2.0/SHA256SUMS.txt)

## 全文「内部一致性」扫描

在「图表与交稿（`consistency`）」模块新增 4 项默认开启、可独立开关的 `ManualOnly` 只读一致性检查：

- **图表首次引用顺序（`citation_first_order`）**　按正文首次出现顺序核对主图/附表/补充图/补充表四个独立系列；仅提醒严格倒序（如先引 `Fig. 3` 后引 `Fig. 1` / `Fig. 2`），不误报草稿跳号（如 `1 → 4`），并结合受保护域可见结果抑制误报。
- **图表引用写法一致（`figure_label_consistency`）**　区分单数（`Fig.`/`Fig`/`Figure`）与复数（`Figs.`/`Figs`/`Figures`），自动跳过题注行及句首 `Figure`/`Figures`；当句中混用多种写法时，按多数派提醒少数派统一格式。
- **单位写法全文一致（`unit_variant_consistency`）**　检查全文混用的单位写法（`mL`/`ml`、`μL`/`uL`/`ul`、`nL`/`nl`、`dL`/`dl`、`h`/`hr`/`hour`、`min`/`mins`/`minute`、`s`/`sec`、`wt%`/`wt.%`/`wt %`、`vol%`/`vol.%`/`vol %`、`rpm`/`RPM`/`r/min`）；对单字母 `h`/`s` 强制要求空格，并排除 XPS 轨道（`C 1s`、`O 1s`）与年代（`1990s`）。
- **英美拼写全文一致（`spelling_variant_consistency`）**　内置 50+ 组常见学术词汇美英拼写对照表（如 `analyze`/`analyse`、`behavior`/`behaviour`、`characterization`/`characterisation`、`color`/`colour`、`center`/`centre`、`modeling`/`modelling`、`sulfur`/`sulphur` 等），按多数派风格提示少数派并给出对应拼写建议。

> 单位与拼写一致性检查不依赖稿件是否包含图表标签，纯文字稿件同样生效。离线工具 `ManuGuide.Core` 与 `ManuGuide.Cli` 同步升级至 `4.2.0`。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，插件 DLL、VSTO 清单与安装包均附有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.2.0.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.2.0.exe).SignerCertificate.Thumbprint
```

```text
a3fdc14bb2a971f274d4806187309be4d79fbdf4c0f99a3e696bfc66f382f412  ManuscriptGuide_Setup_v4.2.0.exe
```

[查看 4.2.0 验收与测试记录](https://github.com/groele/ManuGuide/blob/v4.2.0/docs/QA-v4.2.0.md)

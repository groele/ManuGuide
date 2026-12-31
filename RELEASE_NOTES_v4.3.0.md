# ManuGuide 4.3.0

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.3.0/ManuscriptGuide_Setup_v4.3.0.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.3.0/SHA256SUMS.txt)

## 主图、子图与支撑材料编号遗漏校验

在「图表与交稿（`consistency`）」模块中扩展支撑/补充材料与扩展数据识别，并新增 2 项默认开启、可独立开关的 `ManualOnly` 防遗漏校验：

- **扩展 6 组独立图表系列识别**　在原有主图/主表与补充图/表基础上，全面支持英文 `Supplementary`、`Supplemental`、`Supp.`、`Supporting`、`Supporting Information`、`SI`/`S.I.`、`Extended Data`、`Appendix`、`Fig. S1`/`Fig. S-1` 以及中文 `补充`/`补充材料`/`补充信息`/`支撑`/`支撑材料`/`支持信息`/`附录`/`附`，并将 `Supporting Fig.`、`SI Fig.`、`Fig. S` 统一归入同一补充图系列，`Extended Data` 独立成系列。
- **正文图表引用漏号（`citation_sequence_gap`）**　当同类图表从 `1` 开始引用时，检查正文中是否存在编号跳跃遗漏（例如 `Fig. 1` 与 `Fig. 3` 漏引 `2`，`Supporting Fig. 1` 与 `SI Fig. 3` 漏引 `S2`，`支撑材料图 1` 与 `支撑图 3` 漏引 `S2`，`Extended Data Fig. 1` 与 `3` 漏引 `Extended Data 2`）。结合受保护域可见结果抑制误报。
- **子图编号遗漏与漏引（`subfigure_sequence`）**　识别正文与支撑材料图中的子图引用（如 `Fig. 1a, c`、`Fig. 1(a–c)`、`Fig. S1(a), (b), (d)`、`Fig. S1a–d`、`图 1(a)`）及图注子图定义（`(a)(b)(c)` / `a) b)`），覆盖四类遗漏：
  1. 图注内部子图跳号（如 `Figure 1. (a) SEM; (c) XRD.` → 提醒漏标 `(b)`）；
  2. 正文子图引用跳号（如 `Fig. 1a, c` / `Fig. S1(a), (b), (d)` → 提醒漏引 `(b)` / `(c)`）；
  3. 图注定义了子图但正文分图引用中未出现（仅整体引用 `Fig. 1` 时不误报）；
  4. 正文引用了对应图注中未定义的子图。
- **校验边界说明**　纯文本扫描无法得知从未提及的尾图编号或嵌在位图内的标签；若支撑材料为独立 `.docx`，建议配合「多文件核对」联合校验。
- **离线工具同步**　`ManuGuide.Core` 与 `ManuGuide.Cli` 同步升级至 `4.3.0`。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，插件 DLL、VSTO 清单与安装包均附有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.3.0.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.3.0.exe).SignerCertificate.Thumbprint
```

```text
cb90c02f74eb9dcc9e3244adf33d832111797a50e0d69d154fcf2c459d57e451  ManuscriptGuide_Setup_v4.3.0.exe
```

[查看 4.3.0 验收与测试记录](https://github.com/groele/ManuGuide/blob/v4.3.0/docs/QA-v4.3.0.md)

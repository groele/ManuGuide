# ManuGuide 4.0.4

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.0.4/ManuscriptGuide_Setup_v4.0.4.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.0.4/SHA256SUMS.txt)

## 控制每次批量修改的范围

- **只改一处**　在「批量修复 → 逐项预览」里，对未勾选组中的某条建议点「仅加入此处」。同组其他位置不会一起加入。需要改整组正文时，再点「加入整组」。两者都只改变勾选。点「仅修复此组」则直接执行该组中未跳过的正文修改。
- **排除查找结果之外的修改**　预览达到 8 条就可以查找。查找本身保留原勾选，底部会提示还有多少修改被筛选隐藏。有匹配的已选项时，点「仅保留显示的 N 处」，再核对「修复所选项」的总数。清空查找不会自动加回已排除的位置。标题仍需逐处加入。Word 按耗时分批写入，即使只有几处修改，也可能需要多次 Ctrl+Z 才能全部撤销。
- **固定操作栏**　组内数量显示本次保留的处数和原总数。短暂的扫描提示移到操作栏上方，保留修复按钮、范围提示和恢复点说明。

## 侧栏与正文计数

- 在「备份与设置 → 校对设置 → 面板外观」下点「恢复所有侧栏默认宽度」，可一次重置九个模块。默认宽度为 400 个逻辑像素，150% 缩放时约 600 屏幕像素。较窄的 Word 窗口会限制停靠宽度。
- 当论文没有独立的 Introduction 标题，但有明确的关键词行时，结构式摘要内的 Methods、Results 等小标题不会使摘要文字计入正文。计词仍是估算，非标准章节请用选区复核。
- 修正安装指南的旧链接，命令行工具版本同步为 4.0.4。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，安装包带有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.0.4.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.0.4.exe).SignerCertificate.Thumbprint
```

```text
f4a77fbdaf46709ff08f650494ad49aa0512aa411dc2fcc83fda9d8f208a72d4  ManuscriptGuide_Setup_v4.0.4.exe
```

[查看实测画面、验收结果和已知限制](https://github.com/groele/ManuGuide/blob/v4.0.4/docs/QA-v4.0.4.md)

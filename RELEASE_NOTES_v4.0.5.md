# ManuGuide 4.0.5

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.0.5/ManuscriptGuide_Setup_v4.0.5.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.0.5/SHA256SUMS.txt)

## 扫描准确度与写入安全加固

- **科学排版与语言扫描降误报**　修正科学计数法误改 `2 x 100`、单位空格误伤 XPS 轨道（`C 1s`/`O 1s`）、年代（`1990s`）、CAS 号与复合图号第二项；保护中文混排全角标点、化学定位符（`N,N`、`D,L`）、化学计量比与异质结（`C:N`、`MoS2:WSe2`）及 `arXiv:` 等标识符；避免 `snake_case`、URL、`kB` 与高频生医缩写（`HIV1`、`IC50`、`PC1` 等）被误判上下标；恢复 `et al.`、`vs.`、`e.g.`、`i.e.`、`ca.` 缩写拉丁语正体检查，并统一保护区 `ContentStart` 偏移对齐。
- **Word 写入、撤销与保护区加固**　启用修订跟踪、标记为最终状态或目标选区存在未决修订时拒绝自动改写；撤销记录恢复自动底纹而非残留高亮；单条应用修改纳入 Word `UndoRecord`；兼容无结果域（`XE`/`TC`/`SET`/`RD`）与嵌套域，防止表格列头 `Reference`/`参考文献` 误触发参考文献区屏蔽，并隔离 `$$...$$` 公式块与货币 `$`。
- **备份锁、跨卷同步与段落恢复**　崩溃遗留的 `.lock` 文件可自愈且保持跨进程互斥；跨卷发布先释放流句柄以兼容 FAT32/exFAT；手动备份补齐导出权限校验、完整 `MAX_PATH` 计算与 `Flush(true)` 原子落盘；段落选区恢复增加隐藏文字与混合内联格式拦截；本地 Git 作业对象启用 `KILL_ON_JOB_CLOSE` 与配置校验。
- **DOCX 隐私复查补全**　新增对 `docProps/app.xml`（公司/经理/模板/超链接基址）、`docProps/custom.xml`、新式批注扩展部件、`settings.xml`（`docVar`/`mailMerge`/`attachedTemplate`）、脚注/尾注、文档与页眉页脚超链接及本地路径（`file:`/`\\`）、修订作者及 `<w:txbxContent>` 文本框的脱敏核查。
- **界面稳定性、打包签名与离线工具**　限定结构式摘要关键词前瞻范围防止正文被误吞；批量规则选择器同步方案状态与组内恢复；统一通过 `RunUiAsync` 兜底任务窗格异步事件避免未捕获异常导致 Word 退出；构建流程在生成 VSTO 清单哈希前为插件 DLL 签名并附加 RFC 3161 时间戳；安装器支持清理 Word `Resiliency\DisabledItems` 与更稳健的原子回滚/卸载；`ManuGuide.Core` 与 `ManuGuide.Cli` 同步升级至 `4.0.5`，并补充 MIT `LICENSE`。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，插件 DLL、VSTO 清单与安装包均附有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.0.5.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.0.5.exe).SignerCertificate.Thumbprint
```

```text
65fd78c5cd87040517ad4cdffc6c55687ed74c1044dedd786d09e22b5e531788  ManuscriptGuide_Setup_v4.0.5.exe
```

[查看 4.0.5 验收与测试记录](https://github.com/groele/ManuGuide/blob/v4.0.5/docs/QA-v4.0.5.md)

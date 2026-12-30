# ManuGuide 3.10.0

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v3.10.0/ManuscriptGuide_Setup_v3.10.0.exe) · [SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v3.10.0/SHA256SUMS.txt)

## 从一次返修开始

1. 在 Word 打开本地 DOCX，在「ManuCheck → 备份与设置」中选择「保存副本」。打开「恢复时间线」，将它命名为「送审稿」，写下备注并固定。名称和备注只存于本机。
2. 按需开启「本稿定时备份」。默认关闭，可选 5、10、15、30 或 60 分钟。仅当这份文档处于活动状态时检查，内容未变就跳过。固定的副本额外保留，不占最近 10 份通过校验的定时备份名额。
3. 返修时选中「送审稿」，点「比较差异」。可与当前稿件中尚未保存的编辑或另一份备份比较。除了正文增删，还可查看已对齐段落的字体、字号、段落属性和正文嵌入图片的内容及尺寸变化。实际分页、外链图片、页眉页脚和批注仍需在 Word 中核对。
4. 点「恢复为副本…」另存完整 DOCX，当前稿件保持原样。若已移动或改名，可按原路径查找。打开「管理空间」可查看本稿占用，勾选并确认后才会永久删除。固定项、最新带校验值的副本和旧版副本受保护。清理不影响 Git 版本历史。

## 窗格与批量修复

- 每个 Word 窗口都能独立打开七个功能分组对应的任务窗格。窗格可停靠、浮动和关闭，跟随 Word 主题。排版字体列表只显示本机字体。
- 包含 rc.1 的统一图标和按规则批量修复。先在结果页点「选规则」，查看示例和命中数，再应用到当前筛选范围。重叠或需要人工判断的建议会跳过。
- 两个磁盘文件和 Git 节点的并排比较也会显示检测到的格式与图片变化。Git 版本历史需要在标准位置安装 Git for Windows 或 WinGet MinGit。时间线和本机备份无需 Git。

## 安装与校验

适用于 Windows 桌面版 Word，需要 .NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存文档、完全退出 Word，再运行安装包。安装程序不会强制关闭 Word。升级后在 Word 功能区打开「ManuCheck」。

本版采用新的自签名证书，Windows 或 Office 可能提示发布者不受信任。请核对下载来源及下列 SHA-256。企业设备请遵循组织的签名策略。

```text
909fac8eb71ba9c6667a98b18bb41824c4c7c45835b596fb6bf6858dde5064a6  ManuscriptGuide_Setup_v3.10.0.exe
```

本次更新 Word 插件。离线工具、模板和投稿演练仍可在 [3.9.0 发行页](https://github.com/groele/ManuGuide/releases/tag/v3.9.0) 下载。

[Word 使用指南](https://github.com/groele/ManuGuide/blob/v3.10.0/Manuscript%20guide/README.md) · [自 3.9.0 以来的改动](https://github.com/groele/ManuGuide/compare/v3.9.0...v3.10.0)

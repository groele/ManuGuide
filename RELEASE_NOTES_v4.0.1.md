# ManuGuide 4.0.1

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.0.1/ManuscriptGuide_Setup_v4.0.1.exe) · [SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.0.1/SHA256SUMS.txt)

**安装前请留意数据范围。** 新版单独使用 `settings-v4.json`，只读写 v4 期刊规范。请先保留原有设置和规范，安装后重新配置所需规则。恢复时间线只读取本稿专属目录下带校验值的备份，旧目录中的副本和定时计划不会自动导入。原文件和 Git 稿件历史保留。

![ManuCheck 4.0.1 功能区渲染预览](https://raw.githubusercontent.com/groele/ManuGuide/v4.0.1/docs/images/ribbon-4.0.1.png)

## 在 Word 中核对稿件

- **科学排版**　点「科学核对」一次检查数值与单位、上下标和变量斜体。只想核对一段实验结果时，选中正文，打开分组右下角的窗格，再点「核对选区」。核对结果按规则列出，修改前可以逐项确认。
- **文档统计**　统计全文或选区，查看英文词、汉字、Word 字数、修订及章节分布。设定篇幅上限后可看到剩余量或超出量。统计包含未保存的编辑，改稿后请重新统计。
- **图表与引用**　浏览题注目录，按主稿和补充材料分别检查编号。在「交叉引用」中可从首次提及跳到题注，再回到原文。文献核对支持编号制和作者年份制，基于可见文字提示疑点，需人工复核。

9 个功能组共 36 个命令。切换分组时，每个 Word 窗口只显示最近打开的一个 ManuCheck 窗格，切回时保留草稿。清理只处理能确认归属的插件标记，保留未带插件书签的底纹和批注。

## 安装与校验

适用于 Windows 桌面版 Word，需 .NET Framework 4.7.2 或以上版本和 VSTO 运行时。稿件 Git 版本管理另需 Git for Windows 或 WinGet MinGit。

保存稿件并完全退出 Word，核对 SHA-256 后再运行安装程序。安装包使用自签名证书，Windows 或 Office 可能提示发布者未受信任。

```text
98e25bb107fcc544288ec621ef59f8bfd7d8d23fe711057c0838b84f1ab7a139  ManuscriptGuide_Setup_v4.0.1.exe
```

## 验证范围

496 项检查分组通过，含 349 项工作流、105 项编辑与备份、42 项 Word 实测。已在隔离目录和临时注册表项中验证安装、故障回滚、修复和卸载。已核对安装包内组件与测试组件一致，两份 VSTO 清单签名有效。未覆盖所有 Word 版本或全新电脑上的首次加载。

[Word 使用指南](https://github.com/groele/ManuGuide/blob/v4.0.1/Manuscript%20guide/README.md) · [自 4.0.0 以来的改动](https://github.com/groele/ManuGuide/compare/v4.0.0...v4.0.1)

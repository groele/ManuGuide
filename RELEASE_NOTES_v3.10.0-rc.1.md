# ManuGuide 3.10.0-rc.1

**Word 插件源码预发行版**。本次提供源码和功能区预览图，不含签名安装包。需要直接安装时，请下载 [3.9.0 正式版](https://github.com/groele/ManuGuide/releases/tag/v3.9.0)。离线工具和模板仍沿用 3.9.0。

## 功能区与侧栏

- 点击 ManuCheck 七个分组右下角的小箭头，直接进入对应的侧栏页面。侧栏移除了重复菜单，可一键返回结果或首页。
- 27 个命令使用统一的蓝灰图标。工具栏和侧栏沿用相同图形。按下「仅可修复」即可查看可自动修复的建议，再次按下恢复显示。

## 按规则批量修复

1. 检测全文或选区，在结果页点「选规则」。首次打开时默认选中当前可修复的全部规则。
2. 如只需修复部分问题，点击「清空」，再勾选目标规则。查看每条规则的修改示例、命中处数和跳过原因。
3. 确认范围后点击「修复所选规则」。处理范围沿用当前筛选，其他规则中的重叠建议仍会阻止自动修复。重新检查或改变筛选条件后，请重新核对选择。

## Build and verification

This is a source-only release candidate for the Word add-in. Building a signed installer requires Visual Studio with Office development tools and a local code-signing certificate. The ribbon image is a layout preview made with the embedded icons. It illustrates all commands together, including actions that Word can disable.

[Word guide](https://github.com/groele/ManuGuide/blob/v3.10.0-rc.1/Manuscript%20guide/README.md) · [Changes since 3.9.0](https://github.com/groele/ManuGuide/compare/v3.9.0...v3.10.0-rc.1)

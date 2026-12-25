# Manuscript Guide (Word 论文写作助手插件)

Manuscript Guide 是一款专为 Microsoft Word 打造的论文写作与排版辅助 VSTO 插件。

## 1.3.2 选项卡位置

ManuCheck 不再固定插到「开始」之前。Word 默认在内置选项卡之后追加它。若另一个加载项排在后面，在功能区右键选择「自定义功能区」，选中 ManuCheck 并移至主选项卡列表的最下方，然后点「确定」。Word 会为当前用户保存这一顺序。

## 安装与界面核对

退出 Word 后运行新版 EXE。安装后重新打开 Word，在「ManuCheck → 校对面板」首页底部核对运行版本及来源。正常应显示「ManuCheck 1.3.2 · 本机安装」。可点「复制版本信息」核对 DLL 路径。诊断只包含版本及路径，不会读取论文。

VSTO 清单和安装器使用同一个加载名 Manuscript guide。安装时会识别旧版下划线名称，迁移本插件的加载设置。发现归属不明的旧路径时停止，避免覆盖其他程序。旧开发目录保留原文件。普通 Build、Clean 和 Rebuild 不会注册或注销 Word 加载项。开发者只有在单独的测试用户下才应显式设置 ManuGuideRegisterDevelopment=true 来测试开发版加载，打包时此开关无效。

## 1.3.0 校对流程

1. 在 Word 的 **ManuCheck** 选项卡中选择「校对面板」。首页有全文检测、七个专项、关键词和手动备份。点面板左上角的标志可返回首页，选择「继续校对」回到已有结果。
2. 在结果页按状态、规则或关键词缩小范围。点击卡片定位原文。在建议搜索框内，Enter 定位下一处，Shift + Enter 定位上一处，Esc 清除搜索。原生上下标和 Unicode 角标可能看起来相同，可展开「规则说明」核对。
3. 「修复列表」只处理当前筛选中不冲突的可自动修复项。「全文修复」重新扫描全文，使用前请核对确认框内的范围和数量。取消时保留已完成的批次。手动忽略可以逐条恢复，重新扫描后重置。涉及已修改文本的重叠建议需重新检测。
4. 「导出清单」将当前可见建议及原文片段写入离线 HTML 文件。备份及清单可能含未公开材料，请妥善保管。设置可独立导入导出。
5. 修改功能区图标时，将 ../Tools/GenerateRibbonIcons.cs 与 UI/RibbonIcons.cs 一起编译为命令行工具，引用 System.Drawing 和 System.Xml.Linq，以本项目目录为唯一参数执行。核查生成的 Ribbon1.resx，并运行回归检查。

## 1.2.1 批量修复前的备份

自动备份默认开启。本地文件仍在原目录创建副本。通过 OneDrive 或 SharePoint 打开的普通 .docx 如果显示为网址，插件会将 Word 当前内容导出到本机 %LOCALAPPDATA%\ManuGuide\Backups。副本包含当时未保存的编辑，不会为备份主动保存或切换云端原稿。可从结果栏的“打开备份目录”找到文件。备份包含论文内容，请按需要妥善保管和清理。

备份失败时不会开始批量修改。请检查磁盘空间、写入权限及文档保护状态。无路径的新文档需要先保存。云端带宏、加密、受保护或已签名的文档不支持此导出流程。导出 Word 快照期间可能短暂等待，文件打包和校验在后台完成。

## 扫描与清理

文本建议分批返回，完成扫描后可定位和修复。格式密集或启用“已存在斜体复核”时会做更完整的格式读取。结果超出上限时禁止自动批量修复。更改设置后需重新扫描。

常规清理优先处理带插件标识的书签和审阅项。旧版遗留无书签的底纹，可在“全局设置”中启用“清理无书签的旧版底纹”。按颜色识别可能影响同色手动底纹，默认关闭。详见 [大型文档优化设计](large_document_optimization_design.md)。

## 📦 打包为 Windows 可安装文件 (.exe)

本项目通过统一的 C# 安装程序生成 Windows 安装包（`.exe`）。

### 构建要求 (Build Requirements)
- Windows 10 / 11 操作系统
- 已安装带 Office 开发工具的 Visual Studio，当前用户个人证书库中有可用于代码签名的证书和私钥。构建前将环境变量 MANUGUIDE_SIGNING_THUMBPRINT 设置为该证书的指纹，或将指纹通过 -SigningThumbprint 传给打包脚本。不要向仓库添加密钥。
- 使用 .NET Framework C# 编译器创建自解压包，卸载入口使用安装目录中的副本。可选的 Inno Setup 向导只调用已签名的 EXE。

### 一键打包命令 (Package Commands)

#### 方式一：双击批处理文件
直接在项目根目录下双击运行 `package.bat`。

#### 方式二：PowerShell 命令行
打开 PowerShell 终端，执行：
```powershell
.\build_installer.ps1
```

### 打包产物 (Packaging Output)
打包完成后，生成的安装包将存放在 `dist\` 目录下：
- `dist\ManuscriptGuide_Setup_v1.3.2.exe`

---

## 🚀 插件安装与卸载 (Installation & Uninstallation)

### 插件安装
1. 双击运行 `dist\ManuscriptGuide_Setup_v1.3.2.exe` 安装包。
2. 关闭 Word 后确认安装。发布包使用自签名证书，其他设备可能不信任该证书。1.3.2 自解压版会保留一份安装器供卸载使用，可移动下载的 EXE。
3. 打开 Microsoft Word，在顶部功能区中即可看到 **ManuCheck** 选项卡。

### 插件卸载
在 Windows “设置” -> “应用” -> “已安装的应用” 中找到 **ManuCheck (Manuscript guide for Word)**，点击“卸载”即可自动清理插件文件及相关注册表项。

---

## 🛠️ 项目文件结构

```text
├── Manuscript guide.csproj    # VSTO 插件项目文件
├── Ribbon1.cs                  # 插件功能区界面与交互逻辑
├── ThisAddIn.cs               # Word 插件入口与生命周期管理
├── installer.iss              # Inno Setup 安装包打包配置文件
├── build_installer.ps1        # 编译与生成 exe 安装包的 PowerShell 整合脚本
├── package.bat                # 一键打包批处理命令
└── dist/                      # 编译与打包产物输出目录
```

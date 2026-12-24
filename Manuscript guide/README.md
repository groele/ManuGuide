# Manuscript Guide (Word 论文写作助手插件)

Manuscript Guide 是一款专为 Microsoft Word 打造的论文写作与排版辅助 VSTO 插件。

## 1.2.0 扫描与清理

文本建议分批返回，完成扫描后可定位和修复。格式密集或启用“已存在斜体复核”时会做更完整的格式读取。结果超出上限时禁止自动批量修复。更改设置后需重新扫描。

常规清理优先处理带插件标识的书签和审阅项。旧版遗留无书签的底纹，可在“全局设置”中启用“清理无书签的旧版底纹”。按颜色识别可能影响同色手动底纹，默认关闭。详见 [大型文档优化设计](large_document_optimization_design.md)。

## 📦 打包为 Windows 可安装文件 (.exe)

本项目已集成基于 **Inno Setup** 的自动打包与构建脚本，可一键生成标准 Windows 安装程序（`.exe`）。

### 构建要求 (Build Requirements)
- Windows 10 / 11 操作系统
- 已安装带 Office 开发工具的 Visual Studio，当前用户个人证书库中有可用于代码签名的证书和私钥。构建前将环境变量 MANUGUIDE_SIGNING_THUMBPRINT 设置为该证书的指纹，或将指纹通过 -SigningThumbprint 传给打包脚本。不要向仓库添加密钥。
- 可选 Inno Setup 6。缺少时自动使用 .NET Framework C# 编译器创建自解压包，安装后请保留该 EXE 以便卸载。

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
- `dist\ManuscriptGuide_Setup_v1.2.0.exe`

---

## 🚀 插件安装与卸载 (Installation & Uninstallation)

### 插件安装
1. 双击运行 `dist\ManuscriptGuide_Setup_v1.2.0.exe` 安装包。
2. 关闭 Word 后确认安装。发布包使用自签名证书，其他设备可能不信任该证书。保留安装程序在原路径，卸载入口会使用它。
3. 打开 Microsoft Word，在顶部功能区/加载项中即可看到 **Manuscript guide** 插件。

### 插件卸载
在 Windows “设置” -> “应用” -> “已安装的应用” 中找到 **Manuscript guide**，点击“卸载”即可自动清理插件文件及相关注册表项。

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

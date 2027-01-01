# ManuGuide 4.5.0

[下载 Windows 桌面版 Word 安装包](https://github.com/groele/ManuGuide/releases/download/v4.5.0/ManuscriptGuide_Setup_v4.5.0.exe) · [下载 SHA-256 校验文件](https://github.com/groele/ManuGuide/releases/download/v4.5.0/SHA256SUMS.txt)

## 审稿级深度核查、公式编号看板、本稿忽略抽屉与离线 CI

- **公式编号闭环与看板（`consistency.equation_numbering`）**　核对独立公式行末编号（`(1)`、`(2)`、`(S1)`）的跳号、重号与倒序，检查正文公式引用（`Eq. (1)`、`Equation 2`、`式(1)`）是否缺少对应公式，以及句中 `Eq. (n)` / `Eq. n` 混用；同步在「图表与子图看板」中新增 **`公式` / `补充公式` 编号胶囊矩阵**。
- **统计精度与数值一致性（`DataValueScanner`）**
  - `data.statistical_p_value`：检测 `p = 0.000`、超出 `[0, 1]`、比较符两侧空格缺失及全文 `p`/`P` 大小写混用（自动排除物理功率 `P = 100 W` 等）；
  - `data.plus_minus_precision`：检测均值 ± 误差小数位不对齐（如 `12.5 ± 0.34`、`15 ± 0.2`）；
  - `data.percent_range_consistency`：检测全文混用 `10–20%` 与 `10%–20%`；
  - `data.thousand_separator_consistency`：检测全文大数混用千分位逗号（如 `10,000`）与无分隔写法（如 `50000`）。
- **度符号与温度形近符规范（`punc.degree_prime_homoglyph`）**　安全识别并修复误用的 `º`（`U+00BA`）、`˚`（`U+02DA`）、`∘`（`U+2218`）以及英文语境下的 `℃`/`℉` 为标准 `°` / `°C` / `°F`。
- **摘要独立自洽与文献深度核查**
  - `cap.abstract_acronym_independence`：支持摘要与正文各定义一次缩写而不误报重复；提醒摘要内仅用 1 次的缩写及摘要已定义但正文首次出现未重定义的缩写（含 `SEM`/`AFM` 等常用缩写）；
  - `consistency.abstract_citation_ban`：提醒摘要内违规出现的文献角标（`[1]`）与图表引用（`Fig. 1`、`图 1`）；
  - `consistency.citation_bracket_format`：检测正文文献角标乱序、重复与未压缩连号（如 `[5, 2, 8]` → `[2, 5, 8]`、`[1, 2, 3]` → `[1–3]`）；
  - `consistency.duplicate_bibliography_entry`：检测文末参考文献中 DOI 相同或题名/年份高度重合的重复收录条目，并同步呈现在「图表与子图看板 → 文献引用」中。
- **侧边栏「本稿忽略清单」可展开单条管理**　将结果页顶部的「本稿忽略 (N)」按钮升级为可展开抽屉，支持逐条查看 `(规则 · 原文)` 并 **单条移除**，不必误点后全部清空。
- **工程基建与版本同步**　新增 [.gitattributes](https://github.com/groele/ManuGuide/blob/v4.5.0/.gitattributes) 统一仓库换行符、新增 [.github/workflows/ci.yml](https://github.com/groele/ManuGuide/blob/v4.5.0/.github/workflows/ci.yml) Windows 离线 CI；`ManuGuide.Core` 与 `ManuGuide.Cli` 同步升级至 `4.5.0`。

## 安装与信任提示

适用于 Windows 桌面版 Word、.NET Framework 4.7.2 或更高版本及 VSTO 运行时。先保存稿件并退出 Word，再运行安装包。版本管理功能另需 Git for Windows 或 WinGet MinGit。

**Windows 或 Office 可能提示未知发布者。** 本版沿用 ManuGuide 自签名证书，插件 DLL、VSTO 清单与安装包均附有 DigiCert SHA-256 时间戳。时间戳不能赋予发布者系统信任。安装器不会把证书加入系统信任列表。请核对下载来源、文件校验值和签名证书指纹。

签名证书指纹为 `8010A97506A6992D01525878C4FDC77BBA755FA8`。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath .\ManuscriptGuide_Setup_v4.5.0.exe
(Get-AuthenticodeSignature -LiteralPath .\ManuscriptGuide_Setup_v4.5.0.exe).SignerCertificate.Thumbprint
```

```text
8fb57a55d7bf0a78d7120b87f520c1cf7d557628b2faa748fb71dd7c82f73c73  ManuscriptGuide_Setup_v4.5.0.exe
```

[查看 4.5.0 验收与测试记录](https://github.com/groele/ManuGuide/blob/v4.5.0/docs/QA-v4.5.0.md)

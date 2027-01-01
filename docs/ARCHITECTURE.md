# ManuGuide Architecture & Codebase Conventions

This document defines the modular structure, file-size budgets, naming conventions, and extension workflows for ManuGuide.

## Solution Layout

The Visual Studio solution (`Manuscript guide/Manuscript guide.sln`) manages four .NET Framework 4.7.2 projects:

| Project | Path | Root Namespace | Responsibility |
| --- | --- | --- | --- |
| `ManuGuide.Core` | `Core/ManuGuide.Core.csproj` | `ManuGuide` | Offline, Word-independent manuscript analysis library. Compiles pure-.NET source files linked from `Manuscript guide/Services/`. |
| `ManuGuide.Cli` | `Tools/ManuGuide.Cli/ManuGuide.Cli.csproj` | `ManuGuide` | Read-only command-line runner (`profile`, `text`, `submit`, `package`) built on `ManuGuide.Core`. |
| `Manuscript guide` | `Manuscript guide/Manuscript guide.csproj` | `Manuscript_guide` | Microsoft Word VSTO add-in (scanners, Word COM integration, Git versioning, backups, WPF task panes). |
| `ManuscriptGuide.RegressionTests` | `Tests/ManuscriptGuide.RegressionTests/ManuscriptGuide.RegressionTests.csproj` | `ManuscriptGuide.RegressionTests` | Offline, STA WPF, Word COM, and architecture convention tests. |

Two standalone single-file utilities live under `Tools/` and are compiled directly via `csc.exe` (kept independent of MSBuild):
- `Tools/ManuGuideSetup.cs` — per-user Windows installer/uninstaller.
- `Tools/SetupTests.cs` — isolated installer verification harness.

## Directory & Namespace Mapping

Every production C# file must declare the exact namespace for its folder:

| Folder | Namespace |
| --- | --- |
| `Core/` | `ManuGuide` |
| `Tools/ManuGuide.Cli/` | `ManuGuide` |
| `Manuscript guide/` | `Manuscript_guide` |
| `Manuscript guide/Models/` | `Manuscript_guide.Models` |
| `Manuscript guide/Scanners/` | `Manuscript_guide.Scanners` |
| `Manuscript guide/Services/` | `Manuscript_guide.Services` |
| `Manuscript guide/UI/` | `Manuscript_guide.UI` |

## Enforced Engineering Standards

`CodebaseConventionTests.cs` and `CodebaseHygieneTests.cs` run inside both `--remediation` / `--workspace` and `ArchitectureTests` to enforce these invariants automatically:

1. **One top-level type per file**: Every production `.cs` file declares exactly one namespace-level `class`, `struct`, `interface`, `enum`, or `delegate`.
2. **Standardized file naming**:
   - Single-file types: `<TypeName>.cs` (or `<TypeName>.xaml.cs` for WPF code-behind).
   - Partial type modules: `<TypeName>.<Feature>.cs` with a single PascalCase `<Feature>` suffix and the `partial` modifier (for example, `ManuscriptConsistencyScanner.Equations.cs`, `TaskPaneWPFControl.FigureBoard.cs`, `PackageReader.OpenXml.cs`).
3. **Strict per-file line budget (`<= 400 lines`)**: Every `.cs` file across all four MSBuild projects (excluding auto-generated `*.Designer.cs`) stays at or below 400 lines to keep modules focused, readable, and easy to review.
4. **Centralized version metadata**: `Core/ManuGuideVersion.cs` is the single source of truth for `Current` and `AssemblyVersion`. All four projects reference it through `Properties/AssemblyInfo.cs` (note: `RegressionTests` inherits it via `InternalsVisibleTo` from `Manuscript guide`).
5. **Project/disk & XAML synchronization**: No orphan `.cs` files on disk, no duplicate `<Compile>` or `<Page>` entries, no stale references in any `.csproj`, and every `.xaml` under `Manuscript guide/UI/` is registered as a `<Page>` item.
6. **File encoding, line ending & whitespace hygiene**: Every non-designer `.cs` file across all four projects uses UTF-8 without BOM, CRLF (`\r\n`) endings exclusively, a single trailing newline, and zero trailing spaces or tabs.
7. **Deduplicated & canonically ordered `using` directives**: Every non-designer `.cs` file places `System` / `System.*` before non-`System` namespaces, `using static` after regular imports, and aliases (`using X = ...;`) last, sorted ordinally with zero duplicates.
8. **XAML style separation**: Shared event-free sidebar WPF styles (`Button`, `TextBox`, `ListBoxItem` item container styles, `LocalFontPicker`, `FieldLabel`, `SettingsCard`, `SettingsInput`, `SettingsHeading`, `ColorChip`, `ColorValue`) live in `Manuscript guide/UI/TaskPaneStyles.xaml` and are merged into `TaskPaneWPFControl.xaml`.
9. **Consistent editor settings**: Configured via `.editorconfig` and `.gitattributes` (UTF-8, CRLF for C#/XAML/XML/MSBuild/PowerShell, LF for Markdown/Python/YAML/JSON).

## Extension Recipes

### Add a Diagnostic Scanner Rule
1. Register the rule ID, title, severity, and `AutoFixPolicy` in `Manuscript guide/Services/DiagnosticRuleRegistry.cs`.
2. Implement detection in the appropriate scanner partial (for example, `DataValueScanner.Statistics.cs` or a new `ManuscriptConsistencyScanner.<Feature>.cs` partial) keeping each file `<= 400` lines.
3. Add positive and false-positive regression tests in `Tests/ManuscriptGuide.RegressionTests/`.

### Share Pure-.NET Logic with `ManuGuide.Core`
1. Place the file(s) in `Manuscript guide/Services/` with **zero** dependencies on Word Interop, WPF, or `SettingsManager`/`SettingsStore`.
2. Reference every new `.cs` file in **both** `Manuscript guide/Manuscript guide.csproj` and `Core/ManuGuide.Core.csproj` (via `<Link>Shared\<FileName></Link>`).
3. Verify both `ManuGuide.Cli.csproj` and `Manuscript guide.csproj` compile cleanly.

### Add a TaskPane Sidebar Feature
1. Add UI controls/panels to `Manuscript guide/UI/TaskPaneWPFControl.xaml` (reusing styles from `TaskPaneStyles.xaml`).
2. Place handlers and rendering logic in a cohesive `TaskPaneWPFControl.<Feature>.cs` partial (`<= 400` lines) under `Manuscript guide/UI/`.
3. Register the new `.cs` file in `Manuscript guide/Manuscript guide.csproj`.

## Local Unsigned Build & Verification

The Word add-in supports clean unsigned compilation via `/p:SkipVstoPackaging=true`:

```powershell
# Offline CLI + Core
MSBuild.exe Tools\ManuGuide.Cli\ManuGuide.Cli.csproj /p:Configuration=Release /p:ManuGuidePackageOnly=true

# Word add-in (no certificate or ClickOnce signing needed)
MSBuild.exe "Manuscript guide\Manuscript guide.csproj" /p:Configuration=Release /p:ManuGuidePackageOnly=true /p:SkipVstoPackaging=true

# Regression tests (copies built DLL and runs offline suites + convention guardrails)
MSBuild.exe Tests\ManuscriptGuide.RegressionTests\ManuscriptGuide.RegressionTests.csproj /p:Configuration=Release /p:ManuGuidePackageOnly=true /p:BuildProjectReferences=false
```

GitHub Actions (`.github/workflows/ci.yml`) runs these exact checks on every push and pull request to `main`, followed by `--remediation`, `--backup`, `--workspace`, `--journal-workflow`, and `Tests/test_cli.py`.

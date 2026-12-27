# ManuGuide v3.0.0

ManuGuide now covers the path from editing a manuscript in Word to checking the saved submission files. This release includes the work developed since the last public release, v1.3.2. The Word ribbon is named **ManuCheck**.

## Choose a download

| File | Purpose |
| --- | --- |
| ManuscriptGuide_Setup_v3.0.0.exe | Per-user add-in for Windows desktop Word with the VSTO runtime and .NET Framework 4.7.2 or later. |
| ManuGuide-Offline-v3.0.0.zip | Standalone Windows CLI, .NET Framework library, instructions and synthetic examples. No Word registration. |
| ManuGuide-Templates-v3.0.0.zip | Six editable manuscript profiles and fictional review cases with example reports. |
| SHA256SUMS.txt | SHA-256 hashes of these three files. |

The Windows binaries use a self-signed certificate with subject **CN=ManuGuide VSTO Build 2026** and thumbprint **5F95C1939BBF9ADD286BCB9AEA50DBB052AE4559**. The test system did not trust its root. Windows may show an unknown publisher or block installation under local policy. Compare the result of `Get-FileHash .\ManuscriptGuide_Setup_v3.0.0.exe -Algorithm SHA256` with the release checksum and follow your organization's software policy.

## What changed

- Open the task pane from the native launcher on any of the seven ribbon groups. Select a scope, filter findings, preview changes and recheck after edits. The pane checks the active document and live targets before writing.
- Combine terminology, capitalization, italic or upright text, replacement suggestions and formatting presets by journal. Preview rule scripts, compare imports, save local revisions and restore a revision into an inactive copy.
- Review document state, identity clues, sections, disclosure statements, length limits, numbered or author–year citations and repeated DOIs. Filter the queue by check ID. Export a printable offline report with coverage and incomplete items.
- Compare saved DOCX and UTF-8 TXT files across a main manuscript, separate captions, supplements and a response letter. Reconcile main and supplementary figure and table numbers and explicitly labelled titles. Ambiguous or incomplete input limits the conclusions.
- Use `ManuGuide.Cli.exe text` and `ManuGuide.Cli.exe package` for read-only checks. The [Core guide](Core/README.md) covers the shared analysis library, exit codes and example commands. The add-in compiles the same analysis sources and requires no extra DLL from the CLI package.

## Breaking behavior and compatibility

**Importing settings, importing a journal or recovering a journal revision clears manual and scripted repair permissions.** Review the rules and explicitly grant the permissions you intend to use. Existing local preferences keep their permissions during an in-place upgrade. No migration of manuscript files is required.

Earlier journal files remain readable. Older builds may reject newer script directives. Keep an original copy of any profile you need to share with an older build. The journal exchange schema remains version 2. Treat an item's instance number as local to its profile. Use the check ID and module revision when comparing machine-readable results across builds.

## Upgrade and rollback

1. Save your work, export your settings and journal profiles where available, and close Word. Preserve a separate copy of any existing `%APPDATA%\ManuscriptGuide\settings.json` and `%LOCALAPPDATA%\ManuscriptGuide\JournalVersions` directory. Keep backups private.
2. Run the installer. Reopen Word, select **ManuCheck → 校对面板** and verify the displayed version and load location. Check your rules on a copy before enabling batch corrections.
3. For a first trial, open **校对 → 投稿核验**. To compare files, save them first and choose **多文件核对**. To manage snapshots, open **期刊规范 → 管理 → 版本**. Restored profiles start inactive.
4. To roll back, close Word, uninstall the new add-in via Windows Installed Apps, preserve the new configuration separately, and restore the prior installer and its matching settings backup. The [previous public release](https://github.com/groele/ManuGuide/releases/tag/v1.3.2) predates journal profiles. Keep new profile files separate. The portable CLI can be removed independently.

## Build and verification

Use a Visual Studio Developer PowerShell with the .NET Framework 4.7.2 targeting pack and Office development tools. From the repository root, build and run the independent CLI tests with Python 3.9 or newer.

~~~powershell
MSBuild.exe Tools/ManuGuide.Cli/ManuGuide.Cli.csproj /p:Configuration=Release
python Tests/test_cli.py
~~~

For add-in regression tests use a Windows test profile with desktop Word. Close Word before the integration run. For signed packaging see the [Word build guide](Manuscript%20guide/README.md).

~~~powershell
MSBuild.exe Tests/ManuscriptGuide.RegressionTests/ManuscriptGuide.RegressionTests.csproj /p:Configuration=Release /p:ManuGuidePackageOnly=true /p:SignManifests=false /p:PrepareForRunDependsOn=CopyFilesToOutputDirectory
./Tests/ManuscriptGuide.RegressionTests/bin/Release/ManuscriptGuide.RegressionTests.exe --word
~~~

The candidate was checked on Windows with Word 16.0. Tests included isolated installer upgrade and rollback, journal import from 2.8, document protection, undo, compiled report coverage and Word/CLI comparison on numbered and bilingual examples. The standalone tool was exercised on a machine with Office installed. Installation on a separate user machine, mixed-DPI displays, high contrast and a clean Office-free system remain unverified.

## Limits

The offline tools only inspect supported saved text. The package checker accepts up to 20 files and 8 million characters combined. Each file is limited to 2 million characters and a DOCX to 64 MiB. Confirm fields, revisions, graphics, styles, headers, notes and metadata in Word. A clean report cannot establish complete anonymity, the validity of references, the presence of actual image files or acceptance by a journal. Review exported reports before sharing them.

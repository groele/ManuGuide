# ManuGuide 3.4.0

## What's new

- **Set a journal's word-count rules.** In 投稿要求, exclude a standalone Methods section, include standalone figure and table legends, or combine both. The report shows the counted ranges and the adjustments. Ambiguous or missing boundaries are flagged for review.
- **Record the source of a journal standard.** Open 期刊规范 → 资料 → 来源与版本 to enter the source, revision and review date. Compare those fields before importing. Source text is stored without fetching a website.
- **Check abbreviations across files.** Compare explicit English definitions in the manuscript, separate captions and supplements. Search for an abbreviation and press Ctrl+H to reveal its local hint. Copied results and exported checklists omit these hints. Response letters are excluded from definition comparisons.
- **Protect settings.** Importing a full configuration warns when existing journal metadata would change or disappear. Exports cannot overwrite active settings, lock files or recovery copies.

## Downloads

| File | Purpose |
| --- | --- |
| `ManuscriptGuide_Setup_v3.4.0.exe` | Word add-in for Windows desktop |
| `ManuGuide-Offline-v3.4.0.zip` | Standalone checker and examples for Windows |
| `ManuGuide-Templates-v3.4.0.zip` | Six manuscript templates and review examples |
| `ManuGuide-Journal-Examples-v3.4.0.zip` | Synthetic journal profile, sample texts and two checklists |
| `SHA256SUMS.txt` | SHA-256 checksums for the four packages |

## Installation and compatibility

Export your current settings, close Word, verify the installer against the checksum file and run it. Reopen Word and check the version in the ManuCheck home pane. The installer and standalone tools are self-signed. Windows may report an unknown publisher. The signing certificate is `CN=ManuGuide VSTO Build 2026`, thumbprint `5F95C1939BBF9ADD286BCB9AEA50DBB052AE4559`.

Existing v1 and v2 profiles remain readable. Journals with source metadata use v3. The new `scope exclude_methods` and `scope include_captions` directives require 3.4.0 or later. Keep private links and account information out of exported journal profiles. To roll back, use [3.3.2](https://github.com/groele/ManuGuide/releases/tag/v3.3.2) with the matching settings backup.

## Verification and limits

348 Release checks passed, including isolated Word sessions. The 149 journal workflow checks overlap with that suite. Six isolated installer checks covered installation, rollback, repair, upgrades and removal. The Word and offline text checks agreed on three sample manuscripts.

The release was built with Roslyn and the .NET Framework WPF compiler using verified VSTO manifest templates. Both manifests were regenerated and signed. Normal startup after installation, mixed-DPI displays and live cloud accounts remain unverified. Counts use visible text and recognized headings. Abbreviation checks cover explicit definitions of three to eight uppercase English letters and require human review.

[Word guide](https://github.com/groele/ManuGuide/blob/v3.4.0/Manuscript%20guide/README.md) · [Offline guide](https://github.com/groele/ManuGuide/blob/v3.4.0/Core/README.md) · [Full changes](https://github.com/groele/ManuGuide/compare/v3.3.2...v3.4.0)

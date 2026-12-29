# ManuGuide 3.7.0

This release includes the work previously tested in the local 3.5 and 3.6 candidates. It upgrades directly from the public 3.4.0 release.

## Prepare a revision

- Open **期刊规范 → 规则脚本 → 投稿要求** to select an article type, specify study applicability and set minimum and maximum counts for separate captions, supplements and responses. Blank entries preserve the default behaviour.
- Open **多文件核对** and choose the main manuscript and its attachments. Check the selected roles, then enable the main text check to inspect declarations and submission files together. A response letter cannot supply a missing declaration in the manuscript.
- Compare a proposed profile with the saved version under **样稿试跑**. Review new findings, persistent issues, changes in scope and unavailable evidence. Import or restore a separate inactive copy only after review.
- Run the offline **submit** command to check the same saved manuscript and attachments in a single pass. The **profile** command checks compatibility, conflicts and a sample before import.

## Other changes since 3.4

Saved DOCX checks include revision evidence and document structure. You can correct file roles without removing files. The figure parser handles grouped panels and distinguishes nearby experimental values. Reports use anonymous file labels. Diagnostic errors distinguish the current and proposed profile without repeating custom fields.

## Downloads

| File | Contents |
| --- | --- |
| ManuscriptGuide_Setup_v3.7.0.exe | Add-in for Windows desktop Word |
| ManuGuide-Offline-v3.7.0.zip | Standalone Windows CLI, .NET library and sample inputs |
| ManuGuide-Templates-v3.7.0.zip | Six starting profiles and review examples |
| ManuGuide-Submission-Examples-v3.7.0.zip | A revision walkthrough, before and after reports, figure, terminology and profile exercises |
| SHA256SUMS.txt | SHA-256 checksums of the four downloads |

## Verification

The release build passed 406 distinct regression checks across the workflow and Word editing runs, including 23 new cases and all 383 previous cases. A local Git test exceeded its deadline under load. All four history integrity checks passed on rerun. Separate checks covered nine Word sample scenarios, ten CLI scenarios, four SDK diagnostics and six isolated installer operations. Manuscript synchronization tests used temporary local repositories. Live cloud transport, startup after registering the add-in and mixed-DPI monitors were not tested.

## Upgrade and limits

Back up local settings and close Word before upgrading. The installer is self-signed and Windows may display a trust warning. No trust change is required to inspect the examples. Older journal profiles remain readable. The file, article and study directives require 3.7 or later. Study choices are part of the profile and travel with it. Recheck them for each study before using or sharing a profile. The tool checks textual clues, never authorizes a study or verifies a registry record. Check live fields, comments, metadata and layout in Word.

For rollback, keep the pre-upgrade settings and [3.4.0 installer](https://github.com/groele/ManuGuide/releases/tag/v3.4.0). New directives cannot be interpreted by 3.4.

[Word guide](https://github.com/groele/ManuGuide/blob/v3.7.0/Manuscript%20guide/README.md) · [Offline guide](https://github.com/groele/ManuGuide/blob/v3.7.0/Core/README.md) · [Full changes](https://github.com/groele/ManuGuide/compare/v3.4.0...v3.7.0)

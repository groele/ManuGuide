# ManuGuide 3.8.0

## Review the final files

Keep the same selection in **多文件核对** and choose **重新核对** after saving your revisions. The window identifies changed roles and shows the previous and current counts for outstanding and unverified checks. These counts describe the reports. They do not prove an individual issue was fixed.

Before exporting, ManuGuide verifies the saved file contents, including replacements that preserve size and modification time. An unchanged selection can reuse the reviewed result. If the files have changed, review the updated report and export again. A competing report created or changed during verification will be protected. Choose a new name for existing reports larger than 8 MiB.

## Hand off outstanding items

- In **导出清单**, select **仅列待办** in the file type dropdown. Unverified items stay visible and entries keep their original numbers. Search filters and local hints stay private.
- In the offline CLI, use **--view pending** with **submit** or **package** and **--out**. The default remains the full report. The exit code reflects the entire check. The .NET API provides **PackageResult.ToPendingHtml()**.
- Try the walkthrough in the examples ZIP. Extract all files and open **使用说明.html**. Compare **before.html**, **handoff.html** and **after.html** in the first folder.

## Improve review accuracy

- Check declarations by clause. Incomplete links, pending statements and inconsistent evidence are flagged for review. The tool does not validate approval, registration or the truth of a statement.
- Compare journal policies on the same sample. Changes in body word-count scope, keyword bounds and unresolved study conditions are distinguished from changes in findings.

## Downloads

| File | Contents |
| --- | --- |
| ManuscriptGuide_Setup_v3.8.0.exe | Windows desktop Word add-in |
| ManuGuide-Offline-v3.8.0.zip | Windows CLI, .NET library and samples |
| ManuGuide-Templates-v3.8.0.zip | Six starting profiles and review examples |
| ManuGuide-Submission-Examples-v3.8.0.zip | Offline walkthrough, four exercises and reports |
| SHA256SUMS.txt | SHA-256 checksums for the four downloads |

## Verification

The release assembly passed 312 workflow checks and 108 editing and Word checks in two runs. All 406 checks from 3.7 are included, with 14 additional cases. The 220 journal checks overlap those runs. Separate checks covered nine Word sample scenarios, eleven CLI scenarios, four SDK diagnostics and six isolated installer operations. The declaration detector passed three fresh-process tests with its 150 ms pattern timeout intact. Local repositories were used for synchronization tests. Live cloud transport, startup after registration and mixed-DPI monitors were not tested.

## Upgrade and limitations

Back up local settings and close Word before installing. Windows may warn about the self-signed installer. No profile migration is required. Existing 3.7 directives are supported. Files are checked sequentially. Pause concurrent edits, save the documents and check live comments, revisions, properties and layout in Word. For rollback, retain your settings and the [3.7.0 installer](https://github.com/groele/ManuGuide/releases/tag/v3.7.0).

[Word guide](https://github.com/groele/ManuGuide/blob/v3.8.0/Manuscript%20guide/README.md) · [Offline guide](https://github.com/groele/ManuGuide/blob/v3.8.0/Core/README.md) · [Full changes](https://github.com/groele/ManuGuide/compare/v3.7.0...v3.8.0)

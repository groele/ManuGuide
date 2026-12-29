# ManuGuide 3.9.0

## Check the files that go to reviewers

A journal may ask for a blinded manuscript and a signed response letter. Add both files in Word under **多文件核对**. Choose **隐私复查 · 仅主稿** to check the manuscript for identifying details while keeping the response in the rest of the package review. Choose **隐私复查 · 全部文件** if every attachment should be anonymous. The extra review starts off. Changing the scope clears the old report.

- Review common email formats, labelled ORCID identifiers, author lines and affiliations. For DOCX, also look for populated author properties, comments and their authors, explicit hidden text, and identifying details in standard headers and footers.
- Review missing section references, unreadable XML and oversized parts under **未核验**. Remaining readable checks stay available. The report uses roles and numbers and omits paths, author names, addresses, comment text and link targets.
- Save the submission copy, recheck it, then share the full report or the outstanding items. Both views state the selected privacy scope. ManuGuide leaves the manuscript unchanged.

## Try the example

Extract the examples ZIP and open **使用说明.html**. Exercise 5 uses two DOCX files with the same body and one signed response. Review the original manuscript to see two findings. Select the cleaned manuscript to see none. Include the response in the privacy check to see its email flagged.

For offline use, run the following commands from the CLI folder after copying the three input files from **05-隐私复查**. Use fresh output paths.

~~~powershell
./ManuGuide.Cli.exe package before.docx --response named-reply.txt --privacy main --out initial.html
./ManuGuide.Cli.exe package after.docx --response named-reply.txt --privacy main --out cleaned.html
./ManuGuide.Cli.exe package after.docx --response named-reply.txt --privacy all --view pending --out handoff.html
~~~

Both **package** and **submit** accept **--privacy main** or **--privacy all**. Omitting the switch preserves the previous scope, including the main text checks in **submit**. Existing .NET callers can use the new **PackagePrivacyScope** overloads of **CheckPackage** and **CheckSubmission**.

## Downloads

| File | Contents |
| --- | --- |
| ManuscriptGuide_Setup_v3.9.0.exe | Windows desktop Word add-in |
| ManuGuide-Offline-v3.9.0.zip | Windows CLI, .NET library and samples |
| ManuGuide-Templates-v3.9.0.zip | Six starting profiles and review examples |
| ManuGuide-Submission-Examples-v3.9.0.zip | Offline walkthrough, five exercises and reports |
| SHA256SUMS.txt | SHA-256 checksums for the four downloads |

## Verification

The desktop assembly passed 328 workflow checks and 108 editing and Word checks, including all 420 previous cases and 16 additions. The 236 journal checks overlap those runs. Separate tests covered 13 CLI scenarios, both API overloads, six isolated installer operations and ten Word sample scenarios. The extracted offline CLI reproduced the saved Word privacy report byte for byte.

## Before you submit or upgrade

Only saved files are checked. Pause concurrent edits. Review names, images, filenames, revisions, self-citations, custom properties and dynamic field results manually. No set of automatic checks can certify anonymity.

Back up settings and close Word before upgrading. The installer is self-signed and Windows may display a warning. No profile migration is needed. Tests used synthetic files and local repositories. Startup after production registration, mixed-DPI displays and live cloud transfers remain untested. The [3.8.0 release](https://github.com/groele/ManuGuide/releases/tag/v3.8.0) remains available for rollback.

[Word guide](https://github.com/groele/ManuGuide/blob/v3.9.0/Manuscript%20guide/README.md) · [Offline guide](https://github.com/groele/ManuGuide/blob/v3.9.0/Core/README.md) · [Full changes](https://github.com/groele/ManuGuide/compare/v3.8.0...v3.9.0)

# ManuGuide 3.3.2

## What's new since 3.2.0

- **Follow Word.** Open **ManuCheck → 备份与设置 → 面板外观**. The default follows the Office theme. White, Colorful, Dark Gray and Black have separate palettes. The Windows app mode applies when Office uses the system setting or the Office preference is unavailable. Manual light and dark overrides last until Word exits. High contrast takes priority.
- **Go directly to a task.** Each of the seven ribbon groups opens its own page. Switching pages preserves drafts. While a scan is running, the launcher reveals progress.
- **Compare manuscripts side by side.** Choose **比较文件** to compare two saved DOCX files without Git. Use Ctrl+F to search both columns, F3 to move between matches and F7 to jump between edits. The comparison covers extracted main text. Use Word to review formatting, images and page layout.
- **Review terms and submission issues.** Rank terms by frequency, inspect case variants and add exceptions to a settings draft. Preview spacing changes within a selection. Filter submission issues by severity and use Ctrl+F8 to reach the next unread item.
- **Work with checkpoints.** Search local history by message, date or identifier. Continue from a checkpoint at a new path. Transfers validate document histories and package integrity before updating the destination.

## Downloads

| File | Purpose |
| --- | --- |
| `ManuscriptGuide_Setup_v3.3.2.exe` | Add-in for Windows desktop Word |
| `ManuGuide-Offline-v3.3.2.zip` | Standalone text checker and sample files for Windows |
| `ManuGuide-Templates-v3.3.2.zip` | Six manuscript profiles and review examples |
| `SHA256SUMS.txt` | SHA-256 checksums for all three downloads |

## Installation and compatibility

Close Word before installing. Compare the installer hash with the release checksum file. Reopen Word and check the version at the bottom of the ManuCheck home pane. Existing journal profiles are supported. Back up settings and local history before rolling back to [v3.2.0](https://github.com/groele/ManuGuide/releases/tag/v3.2.0).

The installer and standalone binaries are self-signed. Windows may report an unknown publisher. The installer certificate subject is `CN=ManuGuide VSTO Build 2026` and its thumbprint is `5F95C1939BBF9ADD286BCB9AEA50DBB052AE4559`.

Git for Windows or WinGet MinGit is required for checkpoints and synchronization. Local storage is the default. A complete manuscript history includes the original documents, comments, tracked changes and checkpoint messages. Use only private storage you are authorized to access. Keep manuscripts out of this public source repository.

## Verification

301 Debug and 333 Release checks passed, with overlapping coverage. Release checks included isolated desktop Word sessions. The four Office palettes were rendered across seven pages. Automatic refresh was checked against a local Office preference without changing the user's settings. Switching the Office theme from an installed Word session, mixed-DPI displays and live cloud accounts remain unverified.

[Word guide](https://github.com/groele/ManuGuide/blob/v3.3.2/Manuscript%20guide/README.md) · [Offline guide](https://github.com/groele/ManuGuide/blob/v3.3.2/Core/README.md) · [Full changes](https://github.com/groele/ManuGuide/compare/v3.2.0...v3.3.2)

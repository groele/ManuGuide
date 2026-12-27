# ManuGuide 3.2.0

## Manuscript checkpoints in Word

Save a named checkpoint of a local DOCX, compare saved text, or recover a byte-for-byte copy under a new name. Checkpoints preserve the complete document, including comments and tracked revisions. The preview compares main-story text and does not replace Word's layout comparison. Checkpointing requires Git for Windows or WinGet MinGit. The rest of the add-in works without Git.

Local history is the default. Each document path has a separate repository under the current user's LocalAppData. Select **ManuCheck → 校对 → 稿件版本**. Use **按原路径查找版本** to find history after moving a file.

## Optional manual synchronization

- Configure an HTTPS repository with an existing Git Credential Manager login and a separate manuscript branch, or choose a locally available folder managed by a drive client.
- Inspect both histories first. Downloads advance local history without writing the active document. Divergent histories require a separate copy for manual review.
- Drive exports are standalone Git bundles. Each export includes complete history and consumes additional space. Confirm client synchronization on both machines.
- Use only authorized private storage. Visibility cannot be verified by this add-in. Uploads include document metadata, comments, tracked edits and checkpoint messages. Files and repositories are not encrypted by the add-in. Never use this public source repository for manuscripts.

## Submission checks since 3.0

The Word add-in and standalone package now flag broken visible cross-references, explicit draft markers and unfinished templates. Check terminology and capitalization across the manuscript, captions, supplements and response using a journal profile. Review bilingual body-length boundaries before submission.

## Installation and compatibility

Close Word, verify SHA-256 against the release checksums and run the Windows installer. Existing journal profiles remain supported. The installer and command-line tools are self-signed. Windows may show an unknown publisher. No trust setting changes are required by this update. To roll back, retain a copy of your settings and version repositories, close Word and install the previous release.

The DOCX limit is 64 MiB, with a 16 MiB main XML limit and a 1 GiB per-bundle limit. Only the Word add-in includes version features. The offline CLI remains a local submission checker.

## Verification scope

Regression tests use real local Git, a disposable bare remote, temporary synchronized-folder fixtures and an isolated Word process. They cover stale plans, divergent histories, copy recovery with review metadata, and opt-in controls. Hosted login, remote provider permissions and real drive delivery require verification on the target account. No private document was uploaded for these tests.

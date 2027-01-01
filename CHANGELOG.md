# Changelog

## v4.5.1 - 2027-01-01

- Refactor all 4 MSBuild projects (`ManuGuide.Core`, `ManuGuide.Cli`, `Manuscript guide`, `ManuscriptGuide.RegressionTests`) for single-responsibility modularity: one top-level type per production `.cs` file, `<TypeName>.cs` / `<TypeName>.<Feature>.cs` naming, namespace-folder alignment, and a strict 400-line file size cap across all 396 source and test files (max 394 lines).
- Centralize version metadata in `Core/ManuGuideVersion.cs`, standardize `Properties/AssemblyInfo.cs` across all projects, add all 4 projects to `Manuscript guide.sln`, add `.editorconfig`, add `/p:SkipVstoPackaging=true`, and streamline `.github/workflows/ci.yml`.
- Deduplicate and decompose scanners, insights, and UI code (`PunctuationScanner.Equations.cs`, `DataValueScanner.Statistics.cs`, `ManuscriptConsistencyScanner.SubfigureChecks.cs`, `ManuscriptInsights.cs`, `TaskPaneWPFControl.BatchExecution.cs`, `TaskPaneWPFControl.FigureBoard.cs`), and consolidate pure styles into `UI/TaskPaneStyles.xaml` (reducing `TaskPaneWPFControl.xaml` to 1700 lines).
- Prune ~620 unused `using` directives with deduplicated canonical ordering, and normalize all non-designer `.cs` files to UTF-8 without BOM, CRLF endings, single trailing newline, and zero trailing whitespace.
- Add `CodebaseConventionTests` (4 checks) and `CodebaseHygieneTests` (3 checks) to `--remediation`, plus `docs/ARCHITECTURE.md`.
- Bump centralized version to `4.5.1` (`4.5.1.0`).

## v4.5.0 - 2027-01-01

- Add **equation numbering closure & sidebar board** (`consistency.equation_numbering`): detect duplicate, reversed, and skipped display equation tags (`(1)`, `(S1)`), body citations missing definitions (`Eq. (1)`, `Equation 2`, `式(1)`), and mixed mid-sentence `Eq. (n)` vs `Eq. n` style; integrate `公式` / `补充公式` capsule boards into the Figures & Subfigure sidebar.
- Add **statistical & precision checks** (`DataValueScanner`): `data.statistical_p_value` (`p = 0.000`, out-of-range `[0, 1]`, spacing around operators, `p`/`P` casing mix), `data.plus_minus_precision` (mean ± error decimal alignment), `data.percent_range_consistency` (`10–20%` vs `10%–20%`), and `data.thousand_separator_consistency` (`10,000` vs `50000`).
- Add **degree & temperature homoglyph normalization** (`punc.degree_prime_homoglyph`): convert `º` (`U+00BA`), `˚` (`U+02DA`), `∘` (`U+2218`), and English-context `℃`/`℉` to standard `°` / `°C` / `°F`.
- Add **abstract independence checks** (`ProtectedRangeService.FindAbstractSpans`): `cap.abstract_acronym_independence` (allow one definition in abstract + one redefinition in body; flag single-use abstract acronyms and missing body redefinitions including common acronyms like `SEM`/`AFM`) and `consistency.abstract_citation_ban` (flag `[1]` and `Fig. 1` inside abstracts).
- Add **bibliography & citation bracket checks**: `consistency.citation_bracket_format` (flag unsorted, duplicate, or uncompressed `[1, 2, 3]` -> `[1–3]` bracket citations) and `consistency.duplicate_bibliography_entry` (flag duplicate DOI or normalized title entries in `References`, integrated into `ManuscriptInsights.Citations`).
- Add collapsible **per-manuscript ignore list drawer** in the task pane allowing users to inspect and remove individual ignored entries without clearing the whole list.
- Add repository `.gitattributes` (explicit CRLF/LF/binary normalization) and `.github/workflows/ci.yml` offline CI workflow on `windows-latest`.
- Align `ManuGuide.Core` and `ManuGuide.Cli` at `4.5.0`.

## v4.4.0 - 2026-12-31

- Upgrade the Figures & References (`panelFigures`) sidebar into an interactive **Figure & Subfigure Numbering Board** covering all 6 series (`主图`, `主表`, `支撑图`, `支撑表`, `Extended Data 图`, `Extended Data 表`).
- Add `ReadSubfigureOverviews` in `ManuscriptConsistencyScanner` and structured `FigureBoards` / `FigureSlot` / KPI totals in `ManuscriptInsights`, automatically inserting missing gap slots (e.g., `2 缺`, `S2 缺`), flagging duplicates, uncited captions, missing captions, reversed first citations, and subfigure omissions/mismatches.
- Streamline `panelFigures` vertical layout with a single-row citation-format + scan bar, KPI status strip (`编号完整` / `待核/子图` / `缺号/重号`), collapsible series chip cards (`WrapPanel`), auto-selected issue detail card with clickable subfigure panel chips, and direct jump buttons for citation and caption locations.
- Include board summaries in the copied figures report and add offline + WPF STA rendering regression coverage in `AuditRemediationTests`.
- Align `ManuGuide.Core` and `ManuGuide.Cli` at `4.4.0`.

## v4.3.0 - 2026-12-31

- Expand figure/table series recognition from 4 to 6 series across `ManuscriptConsistencyScanner` and `ManuscriptInsights`, supporting English (`Supplementary`, `Supplemental`, `Supp.`, `Supporting`, `Supporting Information`, `SI`/`S.I.`, `Extended Data`, `Appendix`, `Fig. S1`/`Fig. S-1`) and Chinese (`补充`/`补充材料`/`支撑`/`支撑材料`/`支持信息`/`附录`/`附`) prefixes.
- Add `consistency.citation_sequence_gap` (default-enabled, `ManualOnly`) to detect missing figure/table citation numbers inside continuous series starting at 1 (main, supporting/supplementary, and Extended Data), respecting protected-field evidence.
- Add `consistency.subfigure_sequence` (default-enabled, `ManualOnly`) to detect subfigure/panel omissions and mismatches across body citations (`Fig. 1a, c`, `Fig. 1(a–c)`, `Fig. S1(a), (b), (d)`, `图 1(a)`) and caption definitions (`(a)`, `(b)`, `(c)` / `a)`, `b)`): internal caption gaps, body-only citation gaps, caption-defined panels uncited in panel-level references, and cited panels absent from captions.
- Fix `TryReserveIssue` anchor collision by keeping uncited caption panel warnings on caption lines while keeping missing-in-caption warnings on citation lines; add offline regression tests in `AuditRemediationTests`.
- Align `ManuGuide.Core` and `ManuGuide.Cli` at `4.3.0`.

## v4.2.0 - 2026-12-31

- Add 4 full-document internal consistency rules (default-enabled, `ManualOnly`) to `ManuscriptConsistencyScanner` and `DiagnosticRuleRegistry`:
  - `consistency.citation_first_order`: detect out-of-order first citations across main/supplementary figure and table series without flagging draft numbering gaps.
  - `consistency.figure_label_consistency`: detect mixed mid-sentence English figure reference styles (`Fig.`/`Fig`/`Figure`, `Figs.`/`Figs`/`Figures`) while skipping caption lines and sentence-initial `Figure`/`Figures`.
  - `consistency.unit_variant_consistency`: detect mixed unit variants across the manuscript (`mL`/`ml`, `μL`/`uL`/`ul`, `nL`/`nl`, `dL`/`dl`, `h`/`hr`/`hour`, `min`/`mins`/`minute`, `s`/`sec`, `wt%`/`wt.%`/`wt %`, `vol%`/`vol.%`/`vol %`, `rpm`/`RPM`/`r/min`), requiring whitespace before single-letter `h`/`s` and excluding XPS orbitals (`C 1s`/`O 1s`) and decades (`1990s`).
  - `consistency.spelling_variant_consistency`: detect mixed US/UK academic spelling across 50+ curated word pairs and suggest the majority style.
- Run unit and spelling consistency checks even on pure-text manuscripts with no figure/table labels, and add offline regression coverage in `AuditRemediationTests`.
- Align `ManuGuide.Core` and `ManuGuide.Cli` at `4.2.0`.

## v4.1.0 - 2026-12-31

- Protect modern reference-manager Content Controls (Mendeley Cite, Zotero, Bibliography/Citation, locked controls, and Equation controls) and reference bookmarks (`ZOTERO_BKM_`, `MENDELEY_`, `EN_CITE`, `CSL_CITATION`, `CSL_BIBLIOGRAPHY`, etc.) in both synchronous and cooperative async `ProtectedRangeService` scans.
- Add `ManuscriptIgnoreStore` for persistent per-manuscript ignored `(RuleId, OriginalText)` pairs stored in the manuscript's dedicated recovery metadata directory (`ignore-v4.xml`), surviving same-volume renames without modifying the `.docx` or polluting global `settings-v4.json`.
- Add "本稿忽略" button to review cards and "清空本稿忽略" button to the review summary bar; automatically filter matching issues on subsequent scans and report the hidden count in the footer status.
- Add offline regression coverage for modern citation protection and per-manuscript ignore persistence across same-volume renames.
- Align `ManuGuide.Core` and `ManuGuide.Cli` at `4.1.0`.

## v4.0.5 - 2026-12-31

- Fix high-impact scanner false positives and missed rules across scientific notation (`2 x 100`), unit spacing (XPS orbitals, decades, CAS numbers, compound figure references), bilingual full-width punctuation, chemical/ratio/database colon tokens, `snake_case`/URL/biomedical acronym subscripts, abbreviated Latin phrases (`et al.`, `vs.`, `e.g.`, `i.e.`, `ca.`), sentence-initial wording case, mixed CJK/ASCII spacing bounds, acronym definition trimming, and `ContentStart` alignment for protected ranges.
- Harden Word write safety and recovery: block automatic writes when Track Changes, Final mode, or pending revisions exist in the target range; restore automatic shading on undo; group single-issue acceptance into a Word undo record; handle null-result and nested Word fields, table header `"Reference"` cells, LaTeX block/currency separation, and bookmark cleanup bounds.
- Fix backup lock recovery from orphaned crash lock files without breaking cross-process exclusion; release file handles before cross-volume moves (FAT32/exFAT); enforce DOCX export policy, full `MAX_PATH` digest accounting, durable `Flush(true)` writes, rollback on identity registration failures, inline-format/hidden-text guards during paragraph restore, and Git JobObject termination + local config validation.
- Expand redacted DOCX privacy checks to cover `docProps/app.xml`, `docProps/custom.xml`, modern comment parts, `settings.xml` (`docVar`/`mailMerge`/`attachedTemplate`), footnotes, endnotes, document/header-footer hyperlinks and local file paths, revision authors, and `<w:txbxContent>` text boxes.
- Bound structured-abstract keyword lookahead in word counts, keep heading/bold fallbacks in title protection when style objects are absent, synchronize batch picker profile state and group re-selection, guard all task-pane `async void` entry points with `RunUiAsync`, and route HTML report exports through `SettingsStore.WriteExport`.
- Sign the compiled add-in DLL before VSTO manifest hashing, pass RFC 3161 timestamps to VSTO manifests, harden installer atomic rollback/uninstall/Word `Resiliency\DisabledItems` cleanup, align `ManuGuide.Core` and `ManuGuide.Cli` at `4.0.5` with unified exception redaction and pre-scan output validation, add MIT `LICENSE`, and fix PowerShell 5.1 default paths in `Tests/Run-Regression.ps1`.

## v4.0.4 - 2026-12-30

- Restore the docked widths of all nine modules from the appearance settings. Respect the current display scale and available Word window width.
- Allow individual opt-in within an unchecked batch group. Show the number of hidden edits in the fixed action bar and let users keep only selected matches.
- Keep transient notices above the batch action bar. Show partial group counts and offer an explicit way to select the entire group again.
- Recognize a keyword boundary after structured abstracts when there is no separate Introduction heading.
- Align the offline CLI version with the add-in and support building both with the same private .NET Framework tools.

## v4.0.3 - 2026-12-30

- Group fixes by original text, suggestion and formatting. Keep the action bar visible while scrolling, preview full-document repairs, and recheck the current scope after a single edit.
- Protect titles, heading styles, standalone bold headings and active journal aliases by default. Revalidate exact approved matches and styles after backups and between batches.
- Let a formatting change select the corresponding option. Apply without a separate preview and keep text, bookmarks and shading in a single Word undo record per batch.
- Report estimated main-text, abstract and methods counts separately. Allow authors to exclude Methods and compare a section or selection with its word limit.
- Remember pane widths in logical units. Preserve timeline drafts and filters per manuscript and keep only the most recently opened module visible per Word window.
- Stop outstanding save checks on shutdown, observe Word process exit in regression tests, and support RFC 3161 timestamps on the signed installer.

## v4.0.1 - 2026-12-30

- Add Science Review for the full document or a selection. Use a single formatting snapshot for values, units, subscripts, superscripts and italic variables.
- Use settings-v4.json and journal format v4 only. Read backup history and schedules only from the verified manuscript home. Leave older files untouched.
- Remove untracked shading and comment cleanup. Verify the single current installer without a prior release fixture.
- Show only the last requested ManuCheck pane in each Word window, keeping other modules mounted with their drafts and layout intact.
- Add independent Document Statistics and Figures & References panes with snapshot validation, chapter proportions, length targets, caption inventory, two-way navigation and citation checks.
- Redraw the 36 ribbon commands with separate large and compact artwork. Render at the active window's display scale and reuse the designs on the task pane.

## v4.0.0 - 2026-12-30

- Recheck volume identity, the verified copy and destination history before relinking backup history. Detect interrupted registrations, resume only after explicit confirmation and paginate inspection warnings.
- Search batch previews, revisit skipped rows by keyboard and retain choices across an empty result filter. Report unfinished repairs on cancellation.
- Page through long multilingual selection previews and return to the first change. Check the replaced paragraph after the edit.
- Preserve pane width through temporary window constraints. Improve nested scrolling, keyboard focus and high-contrast controls in floating panes.
- Inspect manuscript backups without writing to the source or history. Explicitly continue a registered local history and schedule after moving a manuscript between volumes. Require a separate confirmation when the selected file differs from the latest verified copy in the manuscript's dedicated backup folder.
- Preview a paragraph from either side of the current manuscript's version comparison and restore its plain text to a checked Word selection. Require a live recovery point and group the change into one undo step.
- Inspect batch corrections individually and exclude specific changes. Preserve the narrowed selection when a bulk command is invoked from the ribbon.
- Keep compact and floating module panes accessible during window, docking and display changes. Add search shortcuts to Keywords and Settings and measure startup and switching for all seven panes.
- Build signed VSTO manifests and the installer with a pinned repository-local Office toolchain. Verify the payload and exercise upgrades in an isolated directory and registry key.

### Backup and version management

- Add adaptive checks at 5, 10 or 30 minutes, optional 30-day tiered retention and separate pre-operation recovery points. Existing schedules keep their interval and ten-copy policy.
- Keep annotations and pins when a registered manuscript is renamed or moved on the same volume. New files at a previously registered address start their own history.
- Allow batch rule selections to be saved locally and matched against current results. Require explicit confirmation to apply changes.
- Copy or export a full changed paragraph as plain text from either side of the version viewer. Preserve the original document.
- Remember docked widths per ribbon module and improve task pane keyboard and accessibility support.

## v3.10.0 - 2026-12-30

### Added

- Schedule backups for a local DOCX, browse the recovery timeline and compare against unsaved Word edits. Restore a full copy to a new file, including when the original has moved.
- Name, annotate and pin important backups. Review storage use and explicitly select copies for deletion after verification.
- Compare common character and paragraph properties and embedded picture changes in both the timeline and the side-by-side version viewer.

### Changed

- Each of the seven ribbon groups now opens an independent task pane per Word window. The formatting pane lists only installed fonts. Includes the ribbon and rule-based batch changes from rc.1.
- Retain ten verified, unpinned scheduled backups in addition to pinned copies. Protect unreadable metadata and recheck file integrity before cleanup.
- Recognize Git for Windows installations with the ucrt64 layout.

## v3.10.0-rc.1 - 2026-12-30

### Added

- Select multiple rules from the current Word review, inspect examples and counts, and apply only the chosen changes. Conflicting and manual suggestions remain excluded.
- Show reasons for skipped suggestions and disable the batch action when the selection is empty.

### Changed

- Open each of the seven task pane pages from its ribbon group. Keep one return shortcut and remove duplicate navigation.
- Share one icon family across all 27 ribbon commands and the task pane. Show the repairable-only filter as a toggle.
- This candidate contains Word add-in source. The signed Windows installer and offline tools remain at 3.9.0.

## v3.9.0 - 2026-12-29

### Added

- Select the main manuscript or all files for a saved-file privacy review in Word, the offline CLI and the .NET library. The extra review is opt-in.
- Check common DOCX author properties, comments and people records, explicit hidden runs, header and footer text, links and fields. Report incomplete coverage separately from findings without copying identifying values.
- Practice double-blind review with two synthetic DOCX files, a signed response and three reproducible reports.

### Changed

- Recognize additional email and ORCID forms, distinguish masked authors from partially disclosed names, and check split Word text runs in headers and footers.
- Discard the previous export when switching scope. Preserve file roles, scope and outstanding coverage in both handoff views.

## v3.8.0 - 2026-12-29

### Added

- Review changed files and compare outstanding and unverified counts when rechecking the same selection in Word.
- Export an outstanding-only handoff from Word, the CLI or the .NET library. Keep full-report item numbers and the original exit status.

### Fixed

- Verify saved input bytes before returning checks and exporting reviewed results. Detect equal-length replacements with restored timestamps and recheck earlier file metadata after the last attachment.
- Refuse silent replacement of a report created or changed by another window during export.
- Separate declaration evidence by clause. Flag incomplete data links, placeholders, doubtful statements and conflicting references to the same condition.
- Distinguish changes in body counting scope, keyword bounds and unavailable consent evidence from resolved or newly introduced issues.

## v3.7.0 - 2026-12-29

### Added

- Configure required, optional and excluded attachment roles in a portable profile. Compare role counts, duplicate contents and possible misclassification before submitting a revision.
- Use explicit study applicability to check ethics, consent, registration and data statements. Unknown conditions require manual review.
- Compare profile revisions on the same sample, including changes in scope and unavailable evidence. Share a redacted review summary.
- Check a saved manuscript and its attachments together with the submit command and CheckSubmission API.

### Compatibility

- Existing profiles remain readable. The article, study and file directives require 3.7 or later. Review study choices before sharing or reusing a profile.

### Included from the 3.6 candidate

- Preview a journal before importing or restoring it. Check portable format, capability requirements, inactive script diagnostics, duplicate matches and conflicting replacements or font styles.
- Compare two saved standards on the same visible sample. Invalidate stale results on changes and keep repair permissions off. Mark unavailable evidence separately.
- Add the local profile command and CheckProfile API for bounded TXT and DOCX trials with redacted reports. Refuse existing output paths.
- Distinguish figure references from nearby experimental values and use a bounded cursor to parse tight panel lists.

### Included from the 3.5 candidate

- Report document structure from the active Word story or saved DOCX file. Missing observations stay unknown. TXT input provides text only.
- Read supported inline revisions as final text and flag them for review. Skip checks that depend on a complete story when an alternate branch cannot be resolved.
- Resolve parent figure numbers in panel groups, repeated labels and full-width lists. Flag unsupported numbering schemes and suppress unreliable missing-item inferences.
- Change package roles without losing the previous manuscript. Invalidate stale findings on changes. Keep stable row numbers across filters, local hints and exported HTML.
- Add keyboard navigation, print styles and dark-mode support to the offline package report.

## v3.4.0 - 2026-12-28

### Added

- Configure separate Methods and figure or table legend counting options in journal profiles, with a breakdown of the included and excluded sections.
- Save source, revision and review date with a journal standard and compare them before import.
- Flag conflicting English abbreviation definitions across manuscripts, captions and supplements. Use Ctrl+H to inspect local hints.

### Changed

- Recompute the length module when counting options change. Preserve unrelated checks and existing script comments.
- Separate local hints from copyable results and exported reports. Warn before a settings import changes or removes journal provenance.

### Fixed

- Protect active settings, locks and recovery copies from accidental export overwrites.
- Recognize terminal punctuation in bibliography headings during cross-file checks.

### Compatibility

- Existing journal profiles remain readable. Profiles with source metadata use v3. New scope directives require 3.4.0 or later. Back up settings before upgrading.

## v3.3.2 - 2026-12-27

### Added

- Open a dedicated page from each of the seven Word ribbon groups. Inspect term frequencies and case variants, draft exceptions and preview selection-only spacing fixes.
- Compare two saved DOCX files without Git. Search both columns, swap sides, filter unchanged paragraphs and jump between edits.
- Search all checkpoint pages by message, date or identifier. Continue from a selected checkpoint in an independent local history.
- Filter the submission queue by severity and jump to the next unread item with Ctrl+F8.

### Changed

- Follow the Word Office theme by default. Support White, Colorful, Dark Gray and Black, session-only overrides and Windows high contrast. Suspend theme checks when hidden or manually overridden.
- Apply common field, list, focus and button styles to panes and dialogs. Preserve draft input during navigation and theme changes.
- Validate reachable manuscript versions and DOCX package relationships before transfer. Read Git objects in bounded batches and avoid redundant downloads.

### Compatibility

- Existing profiles and local checkpoints remain supported. Git is optional for file comparison and document checks. Synchronization stays manual.

## v3.2.0 - 2026-12-27

- Save complete, named DOCX checkpoints in local Git repositories, compare text and restore independent copies.
- Preview and manually synchronize manuscript history with a dedicated HTTPS branch or immutable Git bundles in a local drive folder.
- Block divergent or stale updates and keep active Word files unchanged during recovery.
- Make Git optional for existing Word checks and the offline CLI.

### Submission improvements from the 3.1.0 local candidate

- Surface unresolved Word reference errors, explicit draft markers and unfilled template prompts in submission reports, the offline checker and attachment checks. Show visible paragraph numbers without exporting excerpts.
- Compare enabled journal wording and case rules across saved files. Filter results locally by rule or file role. Keep profile terms out of shared reports. Both package APIs and the CLI support opt-in journal checks.
- Report the body boundaries used for length estimates. Recognize bilingual headings, standalone legends and supplementary sections. Defer ambiguous back matter to the author.
- Fetch each Word object collection once per batch. Validate observable document state immediately before exporting a report.
- The provider catalog adds text.readiness revision 1 and updates length.body to revision 2. Existing journal files and CLI invocations remain supported.

## v3.0.0 - 2026-12-27

### Added

- Check a saved manuscript, separate captions, supplements and a response letter together. Reconcile numbered figures and tables, distinguish supplementary labels and compare explicitly labelled titles.
- Preview journal imports, compare rules, scripts and formatting, save local versions and recover a version as a separate inactive profile.
- Ship a standalone .NET Framework library and a command-line tool for offline submission checks. Their text analyzers and journal compiler are shared with the Word add-in.
- Include stable item IDs and module revisions in reports. Search the pending queue by check ID.

### Changed

- Reuse complete analysis groups according to declared inputs. Re-read live Word state on each pass. Inspect inline and floating objects in cancellable batches.
- Clear both manual and scripted repair permissions on external import and version recovery. Existing local settings retain their permissions.
- Mark unsupported files, unresolved fields and ambiguous numbering as incomplete. Do not infer missing references from an incomplete package.

### Compatibility

Existing journal formats remain readable. Reauthorize intended fixes after import. The standalone tool covers saved text only and does not apply changes. See [migration and verification](RELEASE_NOTES_v3.0.0.md).

### Earlier development milestones included in this release

#### v2.8.0

- Register eight submission modules with stable IDs, revisions, source and blind-disclosure policies. Show active and skipped checks in the Word pane and offline reports.
- Add optional body_words and body_han journal limits with separate estimates. Leave ambiguous or incomplete text unverified and explain the counting boundaries.
- Stream numbered citation checks with bounded buffers and cancellation. Validate review reuse by module identity and revision. Keep live Word checks fresh.

#### v2.7.0

- Add keyboard navigation, multi-term search and temporary review marks for pending submission items. Preserve progress only for the same snapshot. Provide script-free filters in offline reports and print every item regardless of screen filters.
- Reconcile common author lists, grouped year suffixes, month-day entries and Chinese narrative citations. Distinguish physical quantities from dates and check DOI duplicates independently when reference boundaries are reliable.
- Reduce repeated Word property and bookmark calls, detect incomplete author redaction and limit blind-review text scanning to likely candidates.
- Plan equal-length text corrections by changed spans. Preserve mixed character formatting during case changes and stop ambiguous length-changing replacements before writing.

#### v2.6.0

- Add six editable starting profiles and a native journal template picker. Store a copy per journal and preserve existing numbered defaults. Support disjoint forms for section and citation options, limits and declarations.
- Compose submission groups from read-only providers. Check standalone headings and aliases, order, missing and duplicate sections, common author-year citations in both directions, ambiguity and duplicate DOIs. Offer a manual citation mode and explicit missing-item policies.
- Key report reuse on canonical statements, redact custom section names in blind reports, and keep generated profiles advisory.
- Share formatting reads when Word returns uniform styles. Use the same expanded bibliography heading detection for snapshots, live guards and post-write invalidation.

#### v2.5.0

- Compare the latest submission check outcomes in the task pane. Distinguish added, updated and missing rows, preserve the reader's position on unchanged runs, and always export the current full report.
- Refresh Word state on every run. Reuse complete text providers for the same visible text and profile only. Check the active manuscript again after asynchronous validation and before writing the report.
- Reduce scanning overhead for case, italic candidates, CJK spacing, caption checks, references and structure. Detect field markers even after unrelated ADDIN substrings.

#### v2.4.0

- Add a journal requirements form and validated limit/require statements to the local manuscript language. Run abstract, keyword and declaration checks independently of spelling and typographic corrections.
- Add opt-in blind-review checks, read-only checks for saved local core properties, bounded identity cues and offline DOI duplicate detection. No remote lookups or manuscript changes.
- Filter the submission pane by section and compare pending counts across checks. Revalidate the current profile, document and visible-text snapshot before writing an HTML report. Retain an existing report when the manuscript has changed.
- Retain earlier profiles and script sources. Journals using limit or require need version 2.4.0 or later.

#### v2.3.0

- Inspect the active manuscript on demand. Read visible text and field results without updating links or changing selection. Report review state, outstanding marks and linked objects with explicit coverage limits.
- Check bounded abstracts and declaration cues. Reconcile explicit numbered entries with bracket citations and flag unsupported or mixed numbering for manual inspection.
- Review outstanding items, navigate verified unique targets and export a self-contained HTML snapshot. Preserve the earlier review and backup shortcut, invalidate the snapshot on a document switch, and avoid refreshing formula marks when starting a review from this page.

#### v2.2.0

- Compile local .mgs terminology lists into journal rules for spelling, case, italics, upright type and paired replacements. Preview and navigate to the source line before applying a profile.
- Store source separately, share the effective rule set across scans and correction checks, and require both explicit fix directives and per-journal authorization. Imports discard script write consent.
- Resolve duplicate preferred styles and respect word boundaries at the recommended spelling. Read earlier journal files and retain the v1 format for profiles without scripts.

#### v2.1.0

- Expose the native Office dialog launcher in each of the seven ribbon groups. All seven reveal the current pane without changing the active view, filters, unsaved edits or work in progress.
- Preserve journal and settings drafts during navigation. Detect conflicting rule edits or deletion and provide explicit recovery.
- Skip irrelevant numeric passes, walk punctuation candidates directly and index native equations once per snapshot. Revalidate standalone edits against live story boundaries, falling back to the full positional index for ambiguous fields and LaTeX.
- Reuse shading objects, verify mixed runs and honor cancellation before removing owned bookmarks.
- Remove unused scalar font fields from IssueBackup. Native run history remains the source for undo. Rebuild third-party consumers that referenced these fields or the changed snapshot helper signature.

#### v2.0.0

- Coordinate Word operations per pane. Keep only the newest scan, finish each write before accepting another operation and revoke stale notifications on document changes or shutdown.
- Reduce module results in registry order with round-robin quotas independent of worker completion order. Limit the temporary preview to 64 suggestions and build the actionable review once.
- Share an interval-aware Aho–Corasick matcher between keyword and journal checks. Use sparse trie edges and linked suffix outputs. Preserve original offsets across protected gaps.
- Centralize checks for stale bookmarks, protection ranges, revisions and Word text. Invalidate the old review when an edit may change a reference or equation boundary. Retain mixed or recolored shading.
- Open the rule editor on demand, search built-in rules and commit all settings together. Detect stale drafts and external writes, validate settings and preserve unreadable or malformed originals.
- Split the pane host from operation, correction, batch, cleanup, scan, result, keyword and settings handlers. Retire unused legacy EventBus commands. External consumers that referenced these internals must migrate.

#### v1.6.0

- Group literal phrase rules, spelling, case, italic and upright requirements with named paragraph and font presets in switchable journal profiles. New rules start in review-only mode.
- Support individual JSON exchange, import as a separate copy, selection sampling, custom rule categories and inactive rules. Keep earlier personal presets and settings.
- Check preferred forms on rescan, guard conflicting replacements, show formatting targets, and preserve Word undo for style-only and combined changes.
- Add compact review, optional automatic advance, keyboard operations, orphan and widow control, font-only or paragraph-only application, and cancellable cleanup progress.
- Skip unnecessary subscript scans and expensive candidate checks. Retain the existing document protection, range limits and correction guards.

#### v1.5.1

- Use the WPF rule picker with keyboard search and simplify result rows. Respect Windows high contrast colors without changing manuscript marker colors.
- Reuse a validated index for filtering, document order and overlap checks. Revalidate the row references, offsets and eligibility before reuse.
- Limit abbreviation definition searches to relevant windows. Keep Unicode word boundaries and scannable spans.
- Probe small groups of nearby formatting candidates in Word. Fall back to exact retrieval for mixed ranges or failed probes. Skip needless Word calls on a cold cache.
- Reduce repeated Word range and shading lookups during optional recovery of old shading without bookmarks.

#### v1.5.0

- Review a selected passage with document-wide context. Keep the original bounds across navigation, filtering, batch cancellation and rescans. Apply result limits after excluding unrelated locations.
- Offer document-order navigation, preserve the active row through filtering and confine repair and export to the current view.
- Save selected formatting properties as reusable, named profiles. Validate imports and preserve local profiles when reading older settings.
- Flag visible Word cross-reference failures and suspect paired punctuation for manual review only.
- Reduce Word interop calls when clearing a minority of plugin bookmarks among unrelated user bookmarks.

#### v1.4.0

- Add a manuscript tools group to the Word ribbon and persistent navigation in the WPF task pane. Allow users to turn off the pane at startup.
- Sample consistent properties from a Word selection. Preview and apply chosen font and paragraph settings, with five editable presets and one native undo action.
- Detect repeated and misplaced spaces. Offer optional nonbreaking spaces for measurements and figure or table labels. Show the difference in the pane and HTML export.
- Add manual checks for captions, citations of figures and tables, and unfinished draft markers. Keep supplementary series separate.
- Preserve previous scan results on rejected formatting previews. Validate plugin bookmark ownership for the new scanners. Migrate old preferences and replace settings files atomically.

## v1.3.2 - 2026-12-25

- Let Word append ManuCheck after the built-in tabs. Users can order it after other add-ins in Customize Ribbon. All six groups and 24 commands are unchanged.

## v1.3.1 - 2026-12-24

### Added

- Organize 24 Word commands into six ribbon groups. Navigate between the home panel and open findings without losing filters.
- Filter by status, rule or search term, restore ignored suggestions and export an offline HTML checklist with subscript and superscript previews.
- Back up the current state of eligible DOCX files from Word, including files opened through OneDrive or SharePoint URLs. Verify media and document structure before batch edits.
- Show the loaded version in the task pane title and provide copyable source information on the home panel.

### Changed

- Freeze the displayed batch, skip overlapping suggestions and check document identity and edits between batches.
- Reuse scan data across modules and limit expensive Word formatting calls. Preserve custom keyword colors when using a one-time preset.

### Fixed

- Use the Word registration name declared in the VSTO manifest. Migrate known legacy registrations, verify the installed files and roll back interrupted upgrades.
- Prevent ordinary Visual Studio builds and cleans from replacing or removing the installed Word registration.
- Keep ignored findings aligned after edits to repeated text, protect manual formatting and avoid clearing existing markers on empty searches.

### Compatibility

- Close all Word windows before installation. The installer updates the current user only and retains the uninstall program locally.
- The installer and VSTO manifests are self-signed. Protected, encrypted and macro-enabled documents are excluded from live DOCX snapshot export.

## v1.2.0 - 2026-12-24

### Added

- Show text findings while Word checks italic and subscript candidates. Use a bounded full index for dense formatting and explicit review of existing italics.
- Reuse validated document structure across modules and let users opt into legacy shading recovery.

### Changed

- Keep ordinary scans read-only by default and preserve manual highlights during normal cleanup.
- Select a local signing certificate at build time. The source distribution no longer includes a temporary signing file.

### Fixed

- Map positions across Word fields and tables, protect equations, and avoid stale findings after cancellation, edits or settings changes.
- Report truncated casing and italic findings and prevent bulk correction of incomplete results.
- Bound expensive searches and improve handling of scientific labels, number ranges and native subscripts.

### Compatibility

Windows desktop Word, VSTO Runtime and .NET Framework 4.7.2 are required. No document migration is needed. The new signing identity may require publisher approval under local Office policies.

## v1.1.1 - 2026-07-20

### Fixed

- Restored the VSTO Ribbon visual designer by marking `Ribbon1.cs` as a `Form` item instead of a generic component, preventing the `System.Void` base-class designer error.

### Changed

- Saved the `ManuCheck` Ribbon tab layout and naming in the generated designer file.

### Compatibility

Backward compatible; no document or configuration migration is required.

## v1.1.0 - 2026-07-20

### Fixed

- Clear plugin traces across native subscript/superscript Word runs by resetting shading texture, foreground/background colors, and legacy highlight state.
- Prevent all-protected documents from accidentally falling back to full-text scanning.
- Prevent late progressive-result callbacks from contaminating a later scan.
- Honor the configured acronym-definition lag threshold.
- Report partial scanner/index failures instead of silently presenting incomplete results as complete.
- Detect common compact physical labels such as `E_g`, `E_F`, and `k_B` in short captions and table cells.

### Performance

- Added capability-driven snapshots so modules build only the formatting indexes they need.
- Replaced whole-document protected-text scanning with offset-only scannable ranges.
- Added bounded issue budgets and allocation-before-dedup protection.
- Added conservative per-document snapshot/result caching with settings and file-version invalidation.
- Made keyword search cancellable and moved pure matching off the Word UI thread.
- Added a latest-request-wins operation channel for scanning, clearing, searching, and bulk fixes.
- Reduced avoidable regular-expression passes and removed unused Aho-Corasick and legacy cache implementations.

### Safety and UX

- Added global descending mutation plans, overlap reporting, 10-item Word undo batches, verified backups, and post-backup staleness checks.
- Added progressive scan results, result filtering, cache/timing status, cancellation, and explicit truncation reporting.
- Added bounded optional markers for skipped formula regions.
- Added Release regression benchmarks and a real hidden-Word native-subscript cleanup test.

### Compatibility

Backward compatible; no configuration or document migration is required.

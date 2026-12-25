# Changelog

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

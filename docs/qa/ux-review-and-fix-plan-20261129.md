# Desktop UX review and implementation plan

Reviewed 29 November 2026 on Home PC. Written by Codex / ChatGPT, role: visible test executor and UX planner. Status: review completed; fixes proposed, not implemented or owner accepted.

The complete primary journey worked: Dashboard → select DATA → scan → review and approve in a disposable workspace → search the index → export → open the workbook in Microsoft Excel. The interface repeatedly makes users interpret implementation details, scroll through large forms, and search for the next action. Improving the workflow and information hierarchy should come before cosmetic changes.

## Evidence and scope

- [Published screenshot evidence](ux-review-20261129/README.md): all 28 captured states, with stable findings separated from transition frames. [Cross-harness discussion brief](ux-review-20261129/HANDOFF.md).
- Visible mouse/keyboard Computer Use in the installed native Windows application; fresh project-local workspace. No headless browser or Excel COM substituted for this walkthrough.
- Installed application source: `9b3ebda086c879cc1293faf34e36f9e05e5b50ab`. Launch SHA256: `378cb78639305c6fd912f8362ab237e5563ede9186f0b3774b37cdcb4b41dc3a`.
- Current Antigravity source at review start: `cc0ee4cad5d7b77d6f96fc9c946d846f8b2d576b`. Its export fix `1befe84` is newer than the installed package. This review does not establish the UX of a rebuilt latest candidate.
- Scan: 56 source files; 40,494 staged and approved events; populated dashboard: 7,662 documents and 10,978 revisions. Approval was confined to the disposable test workspace.
- Search `PROCEDURE +2642`: 191 events. The search scope was All fields; matches from other project numbers do not by themselves establish a search defect.
- Excel export opened visibly without an observed repair prompt. Read-only XLSX inspection confirmed table `NMDCIndex`, range `A1:AL192`, 191 data rows, 38 columns. Export SHA256: `54191fa1c8654d3455b858b863bb778a3311f702b040f86bb095f8e12440698a`.
- Local evidence and exported workbook: `development-testing/testing/ux-review-20261129/`. Screenshots contain project data and folder names and are published at the owner’s request for cross-harness discussion. Runtime workspace, UIA text dumps and exported workbook remain local; their contents are not needed to assess the UX plan.

This is a UX walkthrough, not full release acceptance. Same-session repeated/partitioned/exception exports, overwrite and cancellation cases, restart persistence, hyperlink targets, keyboard-only access, screen readers, DPI/resolution matrix and Work PC acceptance were not completed in this review. Existing separate test reports retain their own scope.

## Findings

| ID / priority | Observed problem and consequence | Evidence | Proposed correction |
|---|---|---|---|
| UX01 / P1 | Empty dashboard shows zero counts and empty panels without a clear first task. Scan actions are available before a source is configured. | 01, 02, 03 | A state-aware next-step card: Select source → Scan → Review → Browse/export. Explain prerequisites beside unavailable actions. |
| UX02 / P1 | “Select the DATA folder first” remains after a valid selection and during a successful scan. Precondition failure also appears as a job error. | 03, 05, 07, 08 | Separate field validation from job failures; clear resolved messages on state change. Show current status near the triggering action. |
| UX03 / P1 | Running scan provides little useful progress; completed scan exposes a large JSON result and pushes the inventory down. | 07, 08 | Summarize stage, processed/total where available, elapsed time and outcome. Put diagnostics behind an expandable detail control. Do not invent progress or ETA. |
| UX04 / P1 | Review uses tall file cards, raw event IDs and technical-first before/after fields. Large batches require extensive scrolling. Saved/unsaved status and approval impact are hard to assess. | 09–13 | Compact searchable file list, decision counts, persistent actions, explicit saved state and a separate detail pane headed by document number/title/revision. Preserve both save and approval gates. |
| UX05 / P1 | After approval the screen says “Scan source workbooks first.” It does not acknowledge completion or lead to the approved index. | 15 | Distinguish never-scanned, no pending proposal and approval-completed states. Offer Browse approved index and Export. |
| UX06 / P1 | Index starts with metadata and classification internals; document number/title are offscreen. Search syntax is presented mainly as placeholder text. | 17, 18 | Business-first column preset, persistent labels and clear search-scope help. Explain Documents/Revisions/Events grain; retain event detail and traceability. |
| UX07 / P1 | Export starts with 38 checked fields and a long reorder form. Download is below the initial viewport; there is no useful data preview. | 19, 20 | Put scope/count/filter summary, a small preview and Export Excel above the fold. Collapse advanced column controls; provide business and full-audit presets. |
| UX08 / P1 | Successful export feedback is above the viewport while the user remains at the bottom. Yellow success styling resembles warning styling. | 23, 24 | Persistent visible success notification with filename and Open file / Show folder actions; distinguish success, warning and error text/icons. |
| UX09 / P2 | Populated dashboard's long version ID overflows and creates horizontal page scrolling; wide panels underuse available space. | 16 | Responsive cards, human-readable approved time, short version label with full details available, and compact useful charts. |
| UX10 / P2 | Tree-only folder picker requires many expansions for a deep path. Save As uses a generic name. | 04, 22 | Evaluate a modern owned folder picker supporting address entry; suggest an export name that conveys grain/date/scope while retaining user control. |
| UX11 / P2 | Export carries metadata-first ordering into Excel, hiding document details initially. | 25 | Make the business preset useful in Excel immediately; keep full audit fields available. Check widths, wrapping, header freezing and filtering in actual Excel. |
| UX12 / P2 | Rules expose raw configuration terminology. History exposes raw IDs/UTC. Settings puts migration first and reset alongside routine recovery actions. | 26–28 | Group advanced administration separately, use typed rule controls and clear labels, human-readable history, and a separated recovery/danger section with explicit impact confirmation. No destructive actions were tested here. |

Priorities: P1 = high-friction core workflow; P2 = supporting usability and layout. No observed P0 data-loss defect is asserted by this walkthrough. Release verification of the existing export correction remains a separate gate.

## Implementable work packages

### UX-A — Reliable feedback and guided workflow (P1)

Scope: UX01–03 and UX05. Start with `v2/app.js`, `v2/style.css`, `v2/index.html`; confirm current code before editing. Add view-state distinctions and meaningful scan summaries without changing the extraction engine.

Acceptance:

1. Fresh workspace provides one clearly labelled first action. Scan cannot begin without a valid source; the explanation is visible without creating a failed processing job.
2. Selecting a valid source clears the obsolete prerequisite warning. Every running/completed/error state reflects the current job.
3. Scan completion shows source count, extracted/staged count, warnings and a Review next step. Raw diagnostics are optional.
4. Approval completion shows the approved total and Browse/Export actions. Returning later with no pending proposal does not instruct the user to rescan unnecessarily.

### UX-B — Business-first browsing and practical batch review (P1)

Scope: UX04 and UX06. Depends on UX-A's state model. Keep canonical row granularity and existing staged decision semantics.

Acceptance:

1. Initial index viewport shows document number, title, project, revision and relevant status/date without horizontal scrolling to find identity. Technical keys remain accessible in an advanced preset/detail view.
2. Users can identify the current grain, filter scope, result count and page/range. Search has a persistent label and examples for AND/exclusion.
3. Review shows accepted/deferred file counts and the effect on staged records, supports file search/filter, and keeps actions visible while reading a batch.
4. Record comparison begins with human document identity, followed by meaningful changed fields; technical values remain available.
5. Unsaved choices cannot be approved. Save status is explicit. The product-branded approval confirmation states the actual scope/counts, explains deferred files and preserves existing approved records according to the contract.
6. Review does not alter flag gates, partial acceptance rules or lossless event representation.

### UX-C — Short export journey and usable Excel output (P1)

Scope: UX07–08, UX10 export naming, UX11. Depends on UX-B's shared business-field preset. Reuse the existing query/export-policy implementation and native save bridge.

Acceptance:

1. Export from a filtered index retains grain, query, filters and the 191-row reference count. Scope and a small preview are visible before export.
2. Export Excel is available in the initial viewport and remains available while configuring columns. Users can export the standard preset without visiting a 38-row reorder form.
3. Full-audit export remains available; collapsed advanced controls preserve field selection/order and traceability. Presets affect presentation, not canonical stored data.
4. Save/cancel/failure/success have distinct visible outcomes. Success offers safe Open file and Show folder actions. Cancellation never claims a successful export.
5. Open the output in actual Excel: expected data rows/columns, native table, useful identity columns, readable widths and headers. Preserve literal text, leading zeros, existing hyperlink handling and formula safety.
6. Retest the existing `1befe84` same-session download fix in the rebuilt candidate, including repeated exports and the required partitioned/exception workflow. Do not reimplement or mark that fix accepted from this older-package walkthrough.

### UX-D — Dashboard, visual consistency and administration (P2)

Scope: UX09, UX10 folder picker and UX12. Can follow UX-A; coordinate shared styling with UX-B/C.

Acceptance:

1. At target window sizes 1024×768, 1366×768 and 1920×1080, no whole-page horizontal overflow; a deliberately wide data grid may scroll inside its container. Test 100%, 125% and 150% Windows scaling where supported and document actual results.
2. Version/time labels remain readable, with full identifiers in details. Dashboard places the next useful task before secondary charts.
3. Visible focus, labelled inputs, keyboard traversal, readable contrast and consistent success/error states are manually checked; do not claim accessibility conformance without that audit.
4. Rule controls reflect actual types and validation; history shows readable local time while retaining exact UTC/run identity in details.
5. Settings leads with everyday preferences. Migration and destructive recovery have separate placement and impact-specific confirmations; preserve existing recovery protections.
6. Native folder picker remains owned by the app and supports practical navigation/cancellation without changing system security settings.

## Completion and release gates

Implement one package per reviewable slice. Antigravity should attach before/after screenshots from the same visible workflow and identify the exact candidate source SHA/package hashes. Update existing PR #54's dashboard rather than treating this plan as approval or opening duplicate status threads.

Repeat the complete Dashboard → source → scan → review → index → export → Excel journey on the new candidate. Compare the reference counts (7,662 documents / 10,978 revisions / 40,494 events and the 191-event filtered export), explaining any source or configuration change. Check all 56 source workbook hashes before/after. Add targeted tests for changed state transitions, query/export parity and preserved approval gates; do not substitute automated tests for the owner's visible simulation.

Run omitted release cases separately, including repeated exports, save cancellation/overwrite, full partitioned output with exceptions, restart persistence, source hyperlinks and both PC environments. Independent review and owner release/merge decisions remain governed by the active collaboration contract. This plan neither merges nor promotes a package.

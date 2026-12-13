# Requirements traceability

Prototype coverage is separate from implementation acceptance. All identifiers refer to [RC-NMDC-UX-001 v1.0](https://github.com/Harfoushennium/nmdc-doc-index/blob/c67233b951e6c5eaeb8563bc8df1c7fe204da875/docs/architecture/RC-NMDC-UX-001-v1.0.md). Ticket numbers link through the production repository. #56 and #65 govern traceability and production acceptance across all rows.

| Requirement | Ticket | Interactive evidence | Remaining production or prototype boundary |
| --- | --- | --- | --- |
| R01 Navigation | #57 | Collapsible sidebar, help action and stage fading | Browser shell reconstructed |
| R02 Workflow state | #57 | Setup → Files → Classification → Review → Results, processing/cancel/saved/approved states | Session state resets on reload |
| R03 Working grids | #57–58 | Independent highlighting/inclusion, Shift/Ctrl, Ctrl+A, keyboard row navigation, sort and undo | Column resizing/reorder and grid virtualization pending |
| R04 Search/update isolation | #57 | Side-by-side operations, prior view faded, Approved/Proposed portfolio | Existing-workbook adoption represented by sample flow |
| R05 Portfolio | #57 | Project names/count and group totals, expandable searchable list | Synthetic records |
| R06 Source roots | #57 | Picker, multiple folder samples, direct remove/undo, duplicate-path check | Native picker, real overlap and accessibility validation pending |
| R07 File scope | #58 | Include/exclude, check all/invert, reject old logical version, separate prior-contribution removal | Representative dataset |
| R08 Processing and inventory | #58 | Actual sample queue count, cancellation, reused records, unreadable coverage marked unknown | Real parser and inventory outside prototype |
| R09 Coverage issues | #58 | Workbook, worksheet/location, expected/actual, impact and report state | Synthetic retry only |
| R10 Studio results/hierarchy | #59 | Field list, visual tree, distribution, counts and bulk decisions | Drag-and-drop group assignment and arbitrary hierarchy depth pending |
| R11 Wizard | #59 | Six revisitable stages, detection config, scope preview, output heading and draft save | In-memory configuration |
| R12 Seven methods | #59 | Search list/aliases, rules, patterns, direct, derived, manual and combined | Three predefined patterns, CSV/TSV import, no XLSX import or field-dependency graph |
| R13 Rule editor | #59 | Enabled flags, term count, matches, priority, ANY/ALL/NONE, equals/prefix/suffix, cross-field AND/OR, conflict handling | Browser demonstration semantics |
| R14 Completeness | #59 | Required/conditional/optional values, valid blanks with reason, bulk assignment/reopen/undo | Approval decisions reset on rule change. No durable audit store |
| R15 Dynamic columns | #59 | Dynamic heading, include/exclude, Results selection and ordering | In-memory profile, basic string values |
| R16 File review | #60 | File-level filter and before/after, accept/defer/remove with reason/reopen | Comparison shows representative fields and synthetic evidence |
| R17 Approval impact | #60 | Per-group decisions, saved review gate and synthetic snapshot | Session-local approval |
| R18 Extraction repairs | #60, #64 | Review subview, manual issue, numbered report state and retry | Report and retry use sample evidence |
| R19 Excel registers | #61 | Three native tables, latest INDEX, preview, optional Document Explorer, downloaded XLSX | Workbook Explorer is a sample summary. Live selector in app. Microsoft Excel acceptance untested |
| R20 Identity / provenance | #61 | Project and document identities, revisions as strings, source worksheet/row, dynamic classification | Revision file references are synthetic, not actual links |
| R21 Capacity | #61 | Worksheet and hyperlink capacity checks, consent, demo parts/master directory | Stress volumes are hypothetical. Files contain the sample dataset only |
| R22 Delivery | #62 | Select info → Preview → Generate, sample inspection, new workbook or copy, download | Native picker, locked-file and replacement branches remain production scenarios |
| R23 Preserve workbook content | #62 | Versioned copy shows sample owner remarks matched by stable document identity. XLSM update is disabled | Preservation of formulas, macros, pivots, styles, and real backup/atomic replacement requires native verification |
| R24 History | #63 | Compact grid, search/status/date/type filters, date sort, selected details, compare and export | Simulated historical paths |
| R25 Settings/recovery | #63 | Six groups, preference controls, backup/reset/recovery demonstrations | Real engine rollback and data restores outside prototype |
| R26 General support | #64 | Report from any page, evidence preview, report register, health checks, export text | Synthetic diagnostics and local demo only |
| R27 Maintenance workflow | #64 | Profile suggestion, tested update explanation, retry and issue status | No agent or software execution |
| R28 Maintenance safeguards | #64 | Maintenance actions visibly simulated and separate from source records | Real compatibility, package trust and rollback remain production checks |

# RC-NMDC-UX-001 v1.0 — T00 Baseline Reconciliation & Implementation Delta

- **Written by:** Antigravity
- **Role:** Implementation executor (`#55` / `#56`–`#65`)
- **Model:** NOT VERIFIED | **Effort:** NOT VERIFIED
- **Ticket:** `#56` (`T00`) | **Parent Spec:** `#55` (`RC-NMDC-UX-001 v1.0`)
- **Reconciled Runtime Baseline:** `c947df3ef3e8cd411729f9982efac1a02278950f` (`fix/native-desktop-review`, PR `#54`)
- **Contract Docs Source:** `f72aef9089d3e8aa20d10dcad33da641390df8d8` (`docs/nmdc-ux-rev32`, cherry-picked cleanly onto controlled branch `feature/nmdc-ux-rev32`)
- **Preserved Frozen Branches / Data:** `DATA/` (56 read-only workbooks / 40,494 events), `master`, PR `#8`, `#29`, `#42`, `#43` (`54c919e8`), `#44` (`569b20a3`), `#45` (`63a523f4`), `#53` (`d2260a46`), `#54` (`c947df3e`).

---

## 1. Traceability Matrix (`R01–R28` & `C01–C07`)

| ID | Requirement Summary | Existing Baseline (`c947df3e`) | Disposition | Target Files / Modules | Target Ticket |
|---|---|---|---|---|---|
| **R01** | Persistent collapsible sidebar (`Dashboard`, `Files`, `Classification`, `Review`, `Results`; `History`, `Settings` bottom); no raw JSON; faded inapplicable controls | `v2/index.html`, `v2/style.css`, `v2/app.js` (8 flat nav buttons: Dashboard, Sources, Index, Review, Rules, History, Export, Settings) | **Modify** | `v2/index.html`, `v2/style.css`, `v2/app.js` | T01 (`#57`) |
| **R02** | 5-stage workflow `Setup → Files → Classification → Review → Results` with measured progress, no invented percentages | `v2/launcher.py` (`job.json`, `proposal()`, `approved()`) | **Modify** | `v2/launcher.py`, `v2/app.js` | T01 (`#57`) |
| **R03** | Common reusable compact data-grid (stable row ID, checkbox vs highlight, Shift/Ctrl/Ctrl+A, keyboard, sort, resize/reorder, search/filter, undo, detail-on-selection) | `v2/app.js` (`table()`, `editGrid()`) | **New shared module** | `v2/grid.js`, `v2/style.css`, `v2/app.js` | T01 (`#57`) |
| **R04** | Home side-by-side **New Search** / **Update Existing Index**; faded prior index in New Search; Update starts from verified snapshot | `v2/app.js` (`Dashboard`), `v2/launcher.py` (`settings.json`) | **Modify** | `v2/launcher.py`, `v2/app.js` | T01 (`#57`) |
| **R05** | Dashboard expandable searchable Project Portfolio with dynamic main-group counts (`METHODS`/`TECH`), doc/rev/event & approved vs proposed counts | `v2/launcher.py` (`dashboard()`) | **Modify** | `v2/launcher.py`, `v2/app.js` | T01 (`#57`) |
| **R06** | Native multi-source folder picker, checkbox table, Shift range, direct remove with undo (never deletes disk or approved data), overlap/unavailable checks | `v2/launcher.py` (`select()`), `v2/desktop/Program.cs`, `v2/native_dialogs.py` | **Modify + New helper** | `v2/source_roots.py`, `v2/launcher.py`, `v2/app.js` | T01 (`#57`) |
| **R07** | Discovery before extraction; discovered files table, include/exclude, bulk/invert/undo, `Delete` excludes only, explicit separate removal in Update | `v2/launcher.py` (`sources()`, `source_choice()`) | **Modify** | `v2/extraction_coverage.py`, `v2/launcher.py`, `v2/app.js` | T02 (`#58`) |
| **R08** | Job lifecycle reuse + independent workbook/worksheet/table/row/merge coverage inventory (`extracted`, `structural_blank`, `excluded`, `warning`, `UNKNOWN`) | `nmdc_profiler/update_engine.py`, `nmdc_profiler/runtime_engine.py`, `v2/unchanged.py` | **Reuse + New auditor** | `v2/extraction_coverage.py`, `v2/launcher.py` | T02 (`#58`) |
| **R09** | Extended Review Flags with `EXTRACTION` vs `CLASSIFICATION`, worksheet/row/cell/expected/actual, Retry After Fix full rescan | `v2/flag_review.py`, `v2/launcher.py` | **Modify** | `v2/flag_review.py`, `v2/extraction_coverage.py`, `v2/launcher.py` | T02 (`#58`) |
| **R10** | Focused Classification Studio workspace: classifications list, visual hierarchy/distribution, drag/drop draft assignments, manual/bulk correction, undo | `v2/app.js` (`Rules`), `v2/custom_fields.py` | **New module + UI** | `v2/classification_studio.py`, `v2/launcher.py`, `v2/app.js` | T03 (`#59`) |
| **R11** | 6-stage Add/Edit wizard (`Define → Detection → Configure → Requirements → Preview & Review → Excel Output`), live whole-scope before/after, restage | None (flat CSV editors only) | **New** | `v2/classification_studio.py`, `v2/app.js` | T03 (`#59`) |
| **R12** | All 7 deterministic detection methods (Search list + reusable library/import/collision, Conditional rules, Pattern extraction, Direct, Derived, Manual, Combined) | `v2/custom_fields.py` (CONTAINS/ALL TERMS/EXACT/WILDCARD) + `config/classification_rules.csv` | **Reuse + Extend** | `v2/classification_studio.py`, `v2/custom_fields.py` | T03 (`#59`) |
| **R13** | REV24 compact multi-keyword rule table (`ANY`/`ALL`/`NONE`/`EQUALS_ANY`/`STARTS_WITH_ANY`/`ENDS_WITH_ANY`, multi-condition AND/OR, chips, priority/conflict) | `v2/custom_fields.py` | **New** | `v2/classification_studio.py`, `v2/app.js` | T03 (`#59`) |
| **R14** | Completeness (`required`/`conditional`/`optional`), missing required & conflicts block contribution, valid blanks with reason, persistent & stale re-evaluation | None | **New** | `v2/classification_studio.py`, `v2/launcher.py`, `v2/app.js` | T03 (`#59`) |
| **R15** | Dynamic classification output (heading, include/exclude, position, blank representation, reorder/duplicate/remove with undo, mandatory protected) | `v2/custom_fields.py`, `v2/launcher.py` (`view_fields()`) | **Modify** | `v2/classification_studio.py`, `v2/launcher.py`, `v2/app.js` | T03 (`#59`) |
| **R16** | Compact file-level decisions table (filter tabs, old/proposed counts, selected details, eligible-only bulk accept, explicit removal, blockers non-overridable) | `v2/launcher.py` (`proposal()`, `draft_choices()`, `save_choices()`, `approve()`), `v2/app.js` | **Modify** | `v2/launcher.py`, `v2/app.js` | T04 (`#60`) |
| **R17** | Grouped exceptions with contextual return to exact Classification field / parser issue, Save Choices vs Approve gate, main-group impact summary | `v2/launcher.py`, `v2/app.js` | **Modify** | `v2/launcher.py`, `v2/app.js` | T04 (`#60`) |
| **R18** | Extraction Issues subview inside Review, manual issue entry, numbered `PARSER_FIX_REPORTS/0001` outside DATA/project root, Retry After Fix | `v2/flag_review.py`, `v2/launcher.py` (`report_flags()`) | **Reuse + Extend** | `v2/flag_review.py`, `v2/launcher.py`, `v2/app.js` | T04 (`#60`), T08 (`#64`) |
| **R19** | Default macro-free XLSX with 3 mandatory native tables (`INDEX`, `REVISION HISTORY`, `TRANSACTION HISTORY`) + optional `DOCUMENT EXPLORER` | `v2/launcher.py` (`export_bytes()` single `INDEX` sheet) | **Revise (C03)** | `v2/excel_multisheet.py`, `v2/launcher.py` | T05 (`#61`) |
| **R20** | Canonical keys, semantic latest revision ordering (flag ambiguous), available revision links, leading zeros/dates/formula safety, schema mapping | `v2/launcher.py` (`build_document_rows()`, `build_revision_rows()`, `excel_target()`) | **Modify + New** | `v2/excel_multisheet.py`, `v2/export_policy.py` | T05 (`#61`) |
| **R21** | Capacity preflight (`1,048,575` rows, `16,384` cols, `65,530` links/sheet), project/document partitioning, Master Directory + manifest + explicit split consent | `v2/launcher.py` (`partition_plan()`, `export_plan()`) | **Modify + New** | `v2/excel_multisheet.py`, `v2/export_policy.py`, `v2/launcher.py` | T05 (`#61`) |
| **R22** | Guided Results (`Select info → Preview → Generate`), reusable profile + new-field flag, New XLSX / Update Compatible / Versioned Copy, Open Excel / Show Folder | `v2/app.js` (`Export`), `v2/desktop/ExportDelivery.cs` | **Modify + New** | `v2/excel_updater.py`, `v2/launcher.py`, `v2/desktop/Program.cs`, `v2/app.js` | T06 (`#62`) |
| **R23** | Preserve user columns/remarks by stable key (never row number), orphan archival, managed-field conflict detection, safe XLSM/unsupported block, verified backup + atomic replace | `v2/desktop/ExportDelivery.cs` | **New module + reuse** | `v2/excel_updater.py`, `v2/launcher.py` | T06 (`#62`) |
| **R24** | Compact History grid (date/op/ref/desc/status, date range, selected details, exact historical export path, snapshot comparison) | `v2/launcher.py` (`history()`), `v2/app.js` (`History`) | **Modify** | `v2/launcher.py`, `v2/app.js` | T07 (`#63`) |
| **R25** | Settings 6 groups (`General`, `File locations`, `AI Support & Maintenance`, `Engine & updates`, `Backup & recovery`, `Advanced`), last-good backup protection, cache rebuild, controlled reset archive, versioned restore | `v2/recovery.py`, `v2/launcher.py`, `v2/app.js` (`Settings`) | **Reuse + Extend** | `v2/recovery.py`, `v2/launcher.py`, `v2/app.js` | T07 (`#63`) |
| **R26** | AI Support Centre + global header Help/Report Issue button, prefilled diagnostics, privacy preview/redaction, numbered `SUPPORT_REPORTS/0001`, register & root-issue cross-ref | None | **New** | `v2/ai_support.py`, `v2/launcher.py`, `v2/app.js` | T08 (`#64`) |
| **R27** | Agent-agnostic repository maintenance skill (config→profile→adapter→core), structure-based parser profiles, safe fixture, verified update/rollback/retry | `nmdc_profiler/` | **New** | `nmdc_profiler/parser_profiles.py`, `.agents/skills/nmdc-parser-maintenance/SKILL.md`, `v2/ai_support.py` | T08 (`#64`) |
| **R28** | Maintenance scope & bounded safe package verification (reject untrusted/corrupt/incompatible ZIPs, no self-modification or arbitrary code execution) | `v2/package_rc.py` | **New + Reuse** | `v2/ai_support.py`, `v2/package_rc.py` | T08 (`#64`) |

---

## 2. Explicit Old-Contract Deltas & Crosswalk (`C01–C07`)

| Delta | Old Contract / Ticket | New Behavior (`RC-NMDC-UX-001 v1.0`) | Compatibility & Test Disposition |
|---|---|---|---|
| **C01** | `#32` / `#47`–`#51` separate `Sources` & technical-first 8-tab sidebar | Persistent 5-stage workflow sidebar (`Dashboard`, `Files`, `Classification`, `Review`, `Results`) + bottom `History` & `Settings`; Dashboard owns New Search / Update Existing + multi-source folders. | Existing `/api/*` HTTP endpoints and `test_packaged_browser.py` compatibility preserved; updated browser tests cover both new UX stages and existing backend safeguards. |
| **C02** | `#32` / `#39` dedicated live-filter UI & V1 VBA live filter | Working grids retain search/filter/sort; no redundant Excel live-filter module or dedicated live-query-only primary tab required. | `v2/read_model.py`, `/api/index`, and `v2/test_query_parity.py` + `v2/test_scale.py` remain intact and passing. |
| **C03** | `#38` / `#49` single-sheet `INDEX` (event-grain default) | Default standard XLSX export now produces **3 mandatory sheets/tables**: `INDEX` (latest applicable revision per document), `REVISION HISTORY`, and `TRANSACTION HISTORY`, plus optional `DOCUMENT EXPLORER` and capacity partitioning with Master Directory. | Legacy single-sheet `export_bytes(rows, fields, "xlsx")` API retained for backward compatibility and existing single-sheet regression tests (`test_release_export.py`, `test_export_http.py`); new multi-sheet default & capacity planner tested in `test_ux_t05_excel_multisheet.py`. |
| **C04** | Macro-free XLSX only | Macro-free XLSX remains standard default; existing-workbook update (`T06`) inspects target compatibility and blocks unverified XLSM/macro/ActiveX in-place overwrites (offering safe versioned XLSX copy) until physical Excel XLSM round-trip is proven. | Explicit conservative fail-closed policy — zero unverified XLSM claims. |
| **C05** | Parser reports only (`#35` / `#48`) | Separate numbered `SUPPORT_REPORTS/0001` alongside `PARSER_FIX_REPORTS/0001`, independent coverage auditor, structure-based parser profiles, and agent-agnostic maintenance skill. | Existing `PARSER_FIX_REPORTS` format & tests (`test_release_flags.py`) preserved unchanged. |
| **C06** | Reset/restore audit (`#37`) | Retention cannot prune the last verified good backup; controlled reset archives workspace before clearing; restore creates a new consistent recovery version retaining prior audit history. | Existing `test_migration.py` & `test_backup_retention.py` preserved and extended in `test_ux_t07_history_settings.py`. |
| **C07** | Native desktop readiness (`#40`, `#41`, `#46`–`#52`, `#54`) | All native Windows launch/close/dialog/ExportDelivery atomic-commit/security/benchmark/both-PC/real-Excel gates remain in full force. | Zero gates waived; physical Home & Work PC UAT + real Microsoft 365 Excel checks remain explicit owner-PC gates in `T09 (#65)`. |

---

## 3. Resolved T00 Schema & Design Defaults

1. **Canonical Identity & Mandatory Export Fields (`R19–R20`):**
   - `INDEX` (`NMDC_INDEX`): `Project No.`, `Source Family`, `Discipline`, `Category`, `Subcategory`, `Document No.`, `Document Title`, `Company Document No.`, `Latest Revision`, `Latest Event Date`, `Latest Event Status`, `Document Link`, `Source File`, `Source Sheet`, `Source Row`, `Source Cell`, `Original_Hyperlink_Target`, `Source Workbook Path`, `Global_Document_Key` (+ enabled dynamic classification/custom fields).
   - `REVISION HISTORY` (`NMDC_REVISION_HISTORY`): `Project No.`, `Document No.`, `Document Title`, `Revision`, `Revision Event Count`, `Latest Event Date`, `Latest Event Status`, `Document Link`, `Source File`, `Source Sheet`, `Source Row`, `Source Cell`, `Original_Hyperlink_Target`, `Source Workbook Path`, `Global_Document_Key`, `Revision_Key`.
   - `TRANSACTION HISTORY` (`NMDC_TRANSACTION_HISTORY`): Full canonical event-grain columns (`Event_Key`, `Global_Document_Key`, `Revision_Key`, `Project No.`, `Source Family`, `Discipline`, `Category`, `Subcategory`, `Document No.`, `Document Title`, `Revision`, `Event Date`, `Event Status`, `Document Link`, `Original_Hyperlink_Target`, `Source File`, `Source Sheet`, `Source Row`, `Source Cell`, `Source Workbook Path`, plus any extracted transmittal/remarks fields).
2. **Latest Revision Ordering Semantics (`R20`):**
   - Deterministic semantic comparator: (a) parse structured revision tokens (e.g., `Rev 0`, `00`, `01`, `A`, `B`, `C1`, `01A`, `IFA`, `IFC`), rank by verified chronology when `Event Date` is present and unambiguous, otherwise by structured numeric/alpha revision tuple (`numeric < alpha` only when same family; mixed unmapped formats with conflicting dates are explicitly flagged as `AMBIGUOUS_REVISION_ORDER` rather than guessed).
3. **Capacity Thresholds (`R21`):**
   - Per-sheet ceilings: `<= 1,048,575` data rows, `<= 16,384` columns, `<= 65,530` active native hyperlinks. When exceeded, partition by `Project No.` / `Source Family` (keeping complete document histories together), split giant single-document histories only with explicit manifest/directory linkage, and emit `NMDC_MASTER_DIRECTORY.xlsx` + `manifest.json` after explicit owner split consent.
4. **Update Package Trust (`R28`):**
   - Bounded manifest + SHA-256 verification against exact payload files, schema/version compatibility check, rejection of symlinks/path traversal/unlisted files/test-only hosts, mandatory backup before install, and zero arbitrary code execution.

---

## 4. Known Environment Limits (Reported Honestly — Not Waived)

- This Antigravity session runs on a remote Ubuntu 24.04 Linux VM with Python 3.12, Node 22, Playwright Chromium 159, and full hosted Linux + Windows 2022 GitHub Actions CI (including `.NET 4.7.2 csc.exe`, PyInstaller, real WebView2 programmatic `NativeSmoke`, and 56-workbook / 40,494-event corpus benchmarks).
- Physical Home + Work PC visible mouse/keyboard UAT, actual Microsoft 365 Excel link/explorer/XLSM round-trip opens, and real owner legacy `.xlsm` workspace migration remain external owner-PC gates recorded honestly as `BLOCKED (Remote Linux VM) / OPEN for Owner PCs` in `T09 (#65)`.

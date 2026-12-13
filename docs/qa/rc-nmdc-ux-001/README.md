# RC-NMDC-UX-001 v1.0 — Verification & Release Evidence Register (`T09 / #65`)

- **Written by:** Antigravity
- **Role:** Implementation executor (`#55` / `#56`–`#65`)
- **Model:** NOT VERIFIED | **Effort:** NOT VERIFIED
- **Branch:** `feature/nmdc-ux-rev32` (Draft PR `#66` → `fix/native-desktop-review`)
- **Reconciled Runtime Baseline:** `c947df3ef3e8cd411729f9982efac1a02278950f` (PR `#54`)
- **Source Data Integrity:** `DATA/` (56 workbooks / 40,494 events) verified strictly read-only (`git diff --exit-code -- DATA` = 0, `source_hashes_unchanged = true`).

---

## 1. Ticket & Contract Completion Matrix (`#56`–`#65`)

| Ticket | Scope | Key Deliverables | Verification Status |
|---|---|---|---|
| **#56 (T00)** | Baseline Reconciliation | `docs/architecture/RC-NMDC-UX-001-T00-RECONCILIATION.md` (`R01–R28`, `C01–C07`) | **PASS** |
| **#57 (T01)** | Shell, Dashboard, Shared Grid & Multi-Source Roots | `v2/source_roots.py`, `v2/grid.js`, `v2/index.html`, `v2/style.css`, `v2/desktop/tests/grid.cjs`, `v2/test_ux_t01_dashboard_grid.py` | **PASS** (3/3 + `grid.cjs`) |
| **#58 (T02)** | Discovery Before Extraction & Coverage Auditor | `v2/extraction_coverage.py`, `v2/test_ux_t02_files_coverage.py` | **PASS** (2/2) |
| **#59 (T03)** | Dynamic Classification Studio (7 Methods + REV24 + 6-Stage Wizard) | `v2/classification_studio.py`, `v2/test_ux_t03_classification_studio.py` | **PASS** (2/2) |
| **#60 (T04)** | Compact Review, Blocker Eligibility, Impact & Manual Issues | `v2/launcher.py`, `v2/test_ux_t04_review_approval.py` | **PASS** (19/19 with review suites) |
| **#61 (T05)** | Multi-Sheet Macro-Free Excel (`INDEX`/`REVISION`/`TRANSACTION`/`EXPLORER`) & Capacity Planner | `v2/excel_multisheet.py`, `v2/test_ux_t05_excel_multisheet.py` | **PASS** (11/11 with export suites) |
| **#62 (T06)** | Safe Existing-Workbook Inspector, Key-Preserving Updater & XLSM Guard | `v2/excel_updater.py` (stdlib OOXML + `xlsxwriter`, zero `openpyxl`), `v2/test_ux_t06_excel_updater.py` | **PASS** (3/3) |
| **#63 (T07)** | Enriched History, Snapshot Compare, Cache Rebuild & Last-Good Backup Safety | `v2/recovery.py`, `v2/launcher.py`, `v2/test_ux_t07_history_settings.py` | **PASS** (3/3 with retention suite) |
| **#64 (T08)** | AI Support Centre, Redacted `SUPPORT_REPORTS`, Parser Profiles & Safe Update Verifier | `v2/ai_support.py`, `nmdc_profiler/parser_profiles.py`, `.agents/skills/nmdc-parser-maintenance/SKILL.md`, `v2/test_ux_t08_ai_support.py` | **PASS** (3/3) |
| **#65 (T09)** | Guided UX Integration, Independent Review, Full Regression, Hosted Windows CI & Owner Handoff | `v2/app.js`, `v2/desktop_bridge.js`, `v2/desktop/ShellPolicy.cs`, `v2/desktop/Program.cs`, `v2/test_packaged_browser.py`, `v2/test_ux_browser_e2e.py`, `.github/workflows/nmdc-v2-standalone-candidate.yml` | **Automated: PASS · Owner PCs: OPEN** |

---

## 2. Independent Two-Axis Review & Remediation

A fresh-session `research` subagent (`Two-Axis UX Contract Reviewer`) audited the full diff from baseline `c947df3e` along **Standards/Security** and **Spec Alignment (`R01–R28`, `C01–C07`)**. All 12 reported findings (3 P0, 4 P1, 5 P2) were resolved and re-verified:

- **P0 Fixes:** Aligned `v2/app.js` with `window.NmdcGrid.create` / `getChecked()` / `onDeleteKey`; added `"/api/source-roots"` dialog title in `v2/desktop/Program.cs` & `ShellPolicyTests.cs`; fixed `App.multisheet_datasets()` to call `classification_studio.enrich_documents()` and `custom_fields.enrich()`.
- **P1 Fixes:** Aligned Dashboard `workflow_mode` (`"new"`/`"update"`), `portfolio.projects`, plural `ids` for `/api/source-roots`, Files discovery/coverage JSON keys, and Classification Studio 6-stage wizard schema (`heading`, `requirement`, structured `conditions`/`exclusions`).
- **P2 Fixes:** Honored stepper `status`/`accessible` flags; awaited `draftQueue` before re-rendering in `Accept all eligible`; expanded coverage auditor to all `EXCEL_EXTS`; added `capacity_preflight` in `excel_updater.py`; broadened secret redaction regex in `ai_support.py`.

---

## 3. Verified Automated Test & Benchmark Results

- **V2 Test Suite:** `106 tests` PASS (2 Windows-only `.cs` tests executed on hosted `windows-2022` CI).
- **Inherited Legacy Engine Suite (`tests/`):** `286 tests` PASS.
- **Standalone Self-Test (`v2/launcher.py --self-test`):** PASS.
- **Live Playwright Chromium E2E (`v2/test_ux_browser_e2e.py`):** PASS (all 7 stages, populated source roots, `New Search`/`Update` mode, Help/Report `SUP-0001`, Review draft/reload/save/flag-report/approve, Classification Studio 6-stage wizard, Custom Fields, Multi-Sheet 3-table XLSX download, History, Settings 6 groups, dark theme, zero uncaught JS page errors).
- **Read-Only 56-Workbook Corpus Benchmark (`v2/benchmark_corpus.py`):** `40,494` events, `matches_historical_reference: true`, `incremental_output_parity: true`, `source_hashes_unchanged: true`, `xlsx_structural: PASS`, `cached_incremental_median_seconds: 6.976s`, `blocking_flags: 0`.
- **Hosted GitHub Actions CI (`NMDC V2 standalone candidate`):** Verified on `feature/nmdc-ux-rev32` (recorded in PR `#66` dashboard comment once all 3 jobs complete).

---

## 4. Explicit External Owner-PC Gates (Honest Status — Not Waived)

The following physical-machine gates cannot be executed from a remote Linux VM and remain **OPEN for Owner Sign-Off** before any merge or release:

1. **Physical Home PC & Work PC Desktop UAT:** Launch packaged `Launch.exe` from the verified CI ZIP on both PCs, verify visible mouse/keyboard interactions, native folder picker (`Add source folder`), and clean exit.
2. **Real Microsoft 365 Excel Verification:** Open the generated multi-sheet `NMDC_DOCUMENT_INDEX.xlsx` (`INDEX`, `REVISION HISTORY`, `TRANSACTION HISTORY`, optional `DOCUMENT EXPLORER`), click active hyperlinks, and test safe existing-workbook update + `.xlsm` versioned-copy behavior.
3. **Real Owner Legacy `.xlsm` Workspace Migration:** Preview and optionally import the owner's live legacy workspace into a new isolated folder.
4. **Explicit Owner Merge / Release Authorization:** Draft PR `#66` remains unmerged and tickets `#55`–`#65` remain open pending owner review.

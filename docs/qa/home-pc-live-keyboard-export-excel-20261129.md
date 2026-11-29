# Home PC Live Keyboard, Save As Export, and Real Microsoft Excel Verification — 2026-11-29

Written by: Antigravity
Role: Live Home PC UAT / verification executor
Collaboration ID: NMDC-DOC-INDEX-001 / CHC-NMDC-001
Workstream: NDW-NMDC-001 (PR #54 / Issue #52)

## Verified baseline and environment

- Remote PR #54 (`fix/native-desktop-review`) baseline HEAD before this report: `9a779f7a16e476dab78d9072a0b6a0fbf32d56c0`
- Application candidate source: `9b3ebda086c879cc1293faf34e36f9e05e5b50ab` (Artifact `15302900047`, hosted run `46242033745`)
- Verified local package (`LATEST_PACKAGE`):
  - `Launch.exe` SHA-256: `378cb78639305c6fd912f8362ab237e5563ede9186f0b3774b37cdcb4b41dc3a`
  - `NMDC.Engine.exe` SHA-256: `f8b0d709393ecf71b88102bd500ddc6e3eff9f3d1dee99b313cbd3c482eec423`
- Home PC prerequisites verified:
  - OS: Windows 11 (`10.0.26300.0`, interactive Session 1)
  - .NET Framework 4.x Release: `534296` (>= 4.7.2)
  - Evergreen Microsoft Edge WebView2 Runtime: `158.0.4370.45`
  - Microsoft Excel: `16.0.20625.20108` (Build `20625`)
- Source corpus integrity: all 56 read-only `DATA` workbooks verified against baseline SHA-256 hashes before and after testing (`checked=56, mismatches=0`).

## Input method disclosure

Live native UI interactions were driven against the real packaged `Launch.exe` window (and real `#32770` Save As / `Confirm Save As` / `Close application` native dialogs) via Windows UI Automation (`UIAutomationClient`) and Win32 window messages (`PostMessage` / `WM_SETTEXT`) inside the host's isolated `WinSta0` execution desktop. On that isolated desktop, Win32 `SendInput` returned `0` events (OS desktop-input isolation), so search queries were entered via UIA `ValuePattern` on the live WebView2 `<input>` elements. Physical hardware-keyboard typing, DPI/resize breadth, and visual theme inspection on the active interactive desktop remain to be completed by the owner.

## Test results

| Area / Gate | Case | Status | Observed Result |
| --- | --- | --- | --- |
| Rescan (`N03`) | Relocated corpus Full Rescan | PASS (staged) | Full Rescan completed in `14.08s` (under 15s ceiling), staging `40,494` events from 56 read-only sources. Approval safety gate confirmed (`Approve saved choices` disabled while choices unsaved/unchecked, enabled after `Save file choices`). Relocated rescan remains staged; approved snapshot remained `20261129T083502Z-ccb50023` (`40,205` events). |
| Index search & filters (`N06`) | Search `+AND` / `-EXCLUDE` / zero-match / reset / column filter / paging | PARTIAL (UIA PASS; physical keyboard/DPI/theme open) | Baseline `40,205` matching records -> `PROCEDURE`: `3,536` -> `PROCEDURE +2642`: `191` -> `PROCEDURE -2642`: `3,345` (`191 + 3,345 = 3,536` exact parity) -> `ZZZZ_NONEXISTENT_99999`: `0` -> `Reset filters`: `40,205`. Exact column filter (`2642` on `Case ID`): `0`. `Next`/`Previous` paging and 5 filter ComboBoxes responsive. |
| Save As Cancel (`N07`) | C1: Filtered export -> Save As -> Cancel | PASS | Native `#32770` `'Save NMDC export'` dialog opened (`NMDC_DOCUMENT_INDEX.xlsx`). Clicking Cancel wrote `0` files and displayed `'Export save cancelled. No file was written.'`. |
| Save As New File (`N07`) | C2: Filtered export (`PROCEDURE +2642`) -> New XLSX | PASS | Delivered `filtered-proc-2642.xlsx` (`42,787` bytes) in `10.18s`; notice updated to `'Saved filtered-proc-2642.xlsx.'`. |
| Save As Overwrite (`N07`) | C3: Filtered export -> Overwrite existing XLSX | PASS | Native `'Confirm Save As'` prompt appeared; clicking Yes atomically replaced `filtered-proc-2642.xlsx` (`42,787` bytes, updated timestamp, `0` leftover `.tmp`/`.part` files) in `9.71s`; notice `'Saved filtered-proc-2642.xlsx.'`. |
| Save As Empty (`N07`) | C4: Zero-match (`0` rows) -> New XLSX | PASS | Delivered `empty-export.xlsx` (`6,989` bytes) in `10.56s`; notice `'Saved empty-export.xlsx.'`. |
| Save As Partitioned (`N07`) | C5: Full `40,205`-event export -> Consents + Save As ZIP | **FAIL (`HOME-UAT-EXPORT-01`)** | All 3 consent prompts appeared before Save As (1 pre-1900 date, 2,152 literal unsupported links, 2-part split). Save As (`NMDC_INDEX_PARTS.zip`) delivered `full-events-export.zip` (`7,060,025` bytes) in `27.23s`. **HOWEVER**, the automatic second download (`NMDC_EXPORT_EXCEPTIONS.json`) never opened Save As and the completion notice never updated. |
| Same-session 2nd export (`N07`) | Repeated `Download XLSX` in same WebView2 session (after C1 Cancel and after C2 Save) | **FAIL (`HOME-UAT-EXPORT-01`)** | In two separate live sessions, a second `Download XLSX` click ran `/api/export-plan` and `/api/export`, but **never opened a second `Save NMDC export` dialog**. |
| Real Microsoft Excel (`N08`) | Open all 4 exported `.xlsx` files in real Excel `16.0 Build 20625` | PARTIAL (structure PASS; post-relocation link click & Work PC open) | All 4 workbooks opened cleanly with `0` repair prompts, `Macros=False`, `1` sheet (`INDEX`), `1` native Table (`NMDCIndex`), `38` columns, `0` formula errors: `empty-export.xlsx` (1 empty table row, 0 links), `filtered-proc-2642.xlsx` (191 rows, 191 links, leading-zero Revision `'00'` intact), `NMDC_INDEX_001.xlsx` (39,210 rows, 65,530 links), `NMDC_INDEX_002.xlsx` (995 rows, 1,028 links, leading-zero Revision `'01'` intact). Partition total `39,210 + 995 = 40,205`. Note: links in these exports still referenced pre-relocation paths from approved snapshot `20261129T083502Z-ccb50023`, so post-relocation link-click verification requires approving the relocated rescan and re-exporting. Clean Excel quit (`0` leftover `EXCEL.EXE`). |
| Clean owned exit (`N09`) | `Exit application` -> `Close application` (`Yes`) | PASS (idle close) | Across 4 live sessions, both `Launch.exe` and `NMDC.Engine.exe` exited cleanly within `<1s` with `0` orphan processes. Active-scan close and engine-failure close remain NOT RUN. |

## Root cause confirmed for `HOME-UAT-EXPORT-01`

**Finding (`HOME-UAT-EXPORT-01`, severity: blocking for `N07`):**
In the verified PR #54 WebView2 host (`9b3ebda`), **only the first programmatic blob `<a download>` click in a WebView2 session triggers `CoreWebView2.DownloadStarting` and opens `Save NMDC export`**. Any subsequent programmatic blob download in the same session — including:
1. the automatic second download of `NMDC_EXPORT_EXCEPTIONS.json` triggered by `v2/app.js` when `hasExceptions` is true on a full export, and
2. any second `Download XLSX` click after a completed or cancelled export without restarting the app —

is silently suppressed by WebView2/Chromium without firing `DownloadStarting`. Because `v2/desktop_bridge.js` registers a 300-second timeout in `pendingDownloads` waiting for `export-download`, the suppressed download hangs silently and later displays **`"Export save timed out; close Save As and retry."`** even though the primary ZIP/XLSX was delivered cleanly.

## Fix & live verification for `HOME-UAT-EXPORT-01` (2026-11-29)

- **Root cause:** `v2/desktop/Program.cs` unconditionally denied all `CoreWebView2.PermissionRequested` events, including `CoreWebView2PermissionKind.MultipleAutomaticDownloads` from the trusted local app document.
- **Correction:** Added `ShellPolicy.PermissionAllowed(permissionKindName, uri, origin)` allowing only `MultipleAutomaticDownloads` for `IsAppDocument(uri, origin)` while keeping all other permissions and foreign origins denied (`e.Handled = true`).
- **Automated verification:**
  - `ShellPolicyTests.cs`: PASS (including 8 new `PermissionAllowed` allow/deny cases).
  - `ExportDeliveryTests.cs`: PASS.
  - Real WebView2 `NativeSmoke.cs`: PASS (`ExitCode=0`, verifying two sequential `nmdcDesktopSaveDownload` calls in the same session both reach `OnDownload` and cancel cleanly during close).
- **Live 5-export same-session verification** (against locally built `Launch.exe` in isolated test folder `fix-verify-pkg`, without touching `LATEST_PACKAGE`):
  1. Filtered (`PROCEDURE +2642`) → Save As → Cancel: PASS (`Export save cancelled. No file was written.`).
  2. Filtered → Save As → New XLSX (same session): PASS (`42,787` bytes, `Saved same-session-filtered.xlsx.`).
  3. Filtered → Save As → Overwrite XLSX (same session): PASS (`Confirm Save As` → Yes, `42,787` bytes, `Saved same-session-filtered.xlsx.`).
  4. Full Partitioned (`40,205` events) → 3 consent prompts → Save As ZIP (same session): PASS (`7,060,026` bytes).
  5. Automatic second Save As (`NMDC_EXPORT_EXCEPTIONS.json`, same session): PASS (`1,568,039` bytes, `Saved same-session-full.zip and same-session-exceptions.json.`).
  6. Clean exit (`Exit application` → `Yes`): PASS (`0` orphan processes).
- **Governance note:** Hosted CI rebuild, official artifact verification, independent review, and `LATEST_PACKAGE` promotion remain required before closing `HOME-UAT-EXPORT-01` or `N07` on the release candidate.

## Additional Home PC automated/engineering gates (2026-11-29)

- **Hosted CI (`1befe84a20ad38d7256e1dd1851df30efbc1f685`):** GitHub Actions workflow `NMDC V2 standalone candidate` run `46273240823` — **PASS** (`conclusion: success`).
- **Bridge unit suite (`v2/desktop/tests/bridge.cjs`):** **PASS** (dialog, Save As download, native close request, and flush-saves coordination).
- **Startup & occupied-workspace resilience (`N02`, automated diagnostic):**
  - `N02-A` (incomplete package missing `NMDC.Engine.exe`): bounded `NMDC Document Index — startup` dialog, clean exit, `0` orphan engine processes — **PASS**.
  - `N02-B` (second instance on occupied workspace): bounded `NMDC Document Index` refusal dialog, second instance exited cleanly, first instance remained healthy — **PASS**.
- **Home PC repeated performance benchmarks (`B01–B05` / `N12` Home PC half, via `v2/benchmark_release.py` on packaged `NMDC.Engine.exe`, 3 cold + 5 warm trials + 30+ queries, 56 read-only sources, `40,494` events):**
  - Startup (`B01`): max `0.194s` (ceiling `<= 5.0s`) — **PASS**.
  - Full scan median (`B02`): `13.234s` (ceiling `<= 15.0s`) — **PASS**.
  - Unchanged scan median (`B03`): `0.227s` (ceiling `<= 3.0s`) — **PASS**.
  - Query p95 (`B04`): `63.3ms` (`0.0633s`, ceiling `<= 500ms`) — **PASS**.
  - `40,494`-event XLSX export median (`B05`): `9.322s` (ceiling `<= 10.0s`) — **PASS**.
  - Approval median (for owner threshold sign-off): `16.359s` (cold `8.11s`–`9.99s`; warm trials 1–5 `15.92s`–`22.39s`).
  - Source corpus integrity: `source_hashes_unchanged = true` (`56/56`).
  - *Path-length observation:* When temporary workspace nesting exceeded Windows `MAX_PATH` (`263` chars) under a deep OneDrive folder, local source-cache copying failed with `FileNotFoundError`; using a shorter workspace path resolved it.
- **Visible physical UAT status:** Remains explicitly **BLOCKED** in this Antigravity session (no native Windows Computer Use tool; isolated execution desktop returns `SendInput=0`). All items above are labeled engineering/diagnostic/benchmark evidence and do not substitute for visible physical owner UAT.

## Open gates

- Download/verify and promote the official rebuilt candidate artifact from hosted run `46273240823` and obtain independent review of `1befe84`.
- Execute visible mouse-and-keyboard physical UAT (Cases 1–6 in `PROJECT_DOCUMENTATION/ANTIGRAVITY_VISIBLE_TEST_TASK.md`) from a session with active-desktop Computer Use or directly by the owner.
- Complete Work PC acceptance, Work PC repeated benchmarks, legacy migration drill, and owner threshold sign-off (including approval median).
- No merge, cutover, or release authorization is implied by this report.

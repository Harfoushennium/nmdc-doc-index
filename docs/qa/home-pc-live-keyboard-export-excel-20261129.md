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

## Open gates

- Verify hosted CI run and rebuild/promote official candidate package for the `HOME-UAT-EXPORT-01` fix, then obtain independent review.
- Approve the relocated rescan on the disposable workspace, regenerate exports, and verify real Excel source-workbook and document-target link clicks post-relocation (`N08`).
- Complete remaining `N02`, `N04`, `N05`, `N06` (hardware keyboard/DPI/theme/saved views persistence), `N09` (active-scan close), `N10`, repeated performance benchmarks (`N12`), legacy migration drill, and Work PC acceptance.
- No merge, cutover, or release authorization is implied by this report.

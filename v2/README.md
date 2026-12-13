# NMDC Document Index V2 — Native Desktop RC1 candidate

Exports must be saved outside DATA, the workspace and the application package.
Downloads use a private temporary sibling and publish the final name only after
completion; failed saves retain any previous export. Wait for export delivery to
finish before closing the app. Both Exit and the window close button coordinate
pending review saves before engine shutdown.

Extract the entire portable ZIP into a local folder and double-click `Launch.exe`. The application opens in its own resizable Windows desktop window (with a hidden local processing engine `NMDC.Engine.exe` — no browser tab and no console window). Keep all extracted files together in the same folder.

Prerequisites: Windows x64 with **.NET Framework 4.7.2+** and **Microsoft Edge WebView2 Runtime (Evergreen)** already installed (matching the CAD bathymetry desktop app). Python, pip, Node, Git, Office, SDKs, internet access, and administrator rights are **not** required to run the application. No runtime or security setting is installed or modified automatically; if a prerequisite is missing, `Launch.exe` reports the missing requirement before starting a writable engine. Microsoft Excel is required only to inspect exported `.xlsx` workbooks during physical acceptance. No operational `DATA` or user state is included in the ZIP.

The default workspace is `%LOCALAPPDATA%\NMDCIndexV2` and the embedded WebView2 profile is stored separately under `%LOCALAPPDATA%\NMDCIndexV2-WebView` (the extracted portable folder stays read-only). For acceptance testing, use `Run-UAT.ps1` and `UAT-GUIDE.md` to verify every file checksum, record environment details, and launch an isolated workspace (`Launch.exe --workspace "path"`). This candidate is not production approved; keep V1 and Candidate 09 available.

## Guided workflow — RC-NMDC-UX-001

Check the running Build revision in the left sidebar against `manifest.json`.
The package manifest pins the exact source commit and UI asset checksums. An
older build is not interchangeable with the UX-upgraded candidate.

1. **Dashboard:** choose New Search or Update Existing Index. Add source
   folders using the native picker; check included folders, save the selection,
   then Discover Files. Removing a folder from configuration does not delete it
   from disk. New Search stages an isolated proposal while preserving the prior
   approved snapshot.
2. **Files:** review discovered workbooks, exclude unwanted files and save
   changes before scanning. Inspect extraction coverage and exact source
   exceptions. Unreadable inputs and unknown rows are not silently accepted.
3. **Classification:** define a field in the six-stage wizard. Choose the
   detection method, configure rules/lists, set requirements, preview/review
   values and choose Excel output. Existing approved classifications remain
   pinned until the proposed changes are restaged and approved.
4. **Review:** inspect file-level differences and extraction issues, save
   choices and flag decisions, then explicitly approve. Deferral retains prior
   approved contributions where applicable. Correct unresolved parser issues
   and rescan; generating a report does not prove that an issue was fixed.
5. **Results:** select required information, preview the output, then Generate
   & Save. The standard workbook has separate INDEX, REVISION HISTORY and
   TRANSACTION HISTORY tables. INDEX presents the latest applicable revision;
   history retains the original revision/event detail. Optional Explorer and
   partitioned output are subject to preview and capacity checks. Native links
   and real Excel behavior still require acceptance. Existing workbook updates
   require a compatibility inspection, exact preview and verified backup;
   unsupported features require a separate copy, not destructive replacement.

History provides a compact operation table and approved snapshot comparison.
Settings groups preferences, file locations, AI support, updates, recovery and
advanced controls. Help / Report Issue is available from every page. Review
and redact explicitly selected evidence before sharing a support report.

Legacy event-grain exports and index query capabilities remain available as
advanced/compatibility workflows; they are not the default standard workbook.
This package remains a candidate until the recorded acceptance requirements
have been verified. UI asset equality and hosted browser checks do not prove
visual or physical desktop acceptance.

Settings provides read-only legacy preview, confirmed side-by-side import into a new workspace (with optional verified moved-`DATA` remap), verified backup/isolated restore, undo, and reset. Unsupported or inaccessible legacy content blocks import instead of silently defaulting. Backups retain the newest ten verified bundles by default (Settings allows 1–100); preserve archival copies outside that managed folder before further operations. Reset retains settings and audit history after creating a verified backup. Launch an imported or restored workspace separately via `Launch.exe --workspace "path"`; the active workspace and legacy baseline are never overwritten.

Close the window or click **Exit application** to stop cleanly. Closing flushes pending review/flag draft saves first (or cancels close with a clear message if a save has not completed). If a scan is running, closing offers safe cancellation and waits for the next safe boundary (or refuses close until safe). A second writer to the same workspace is refused. Interrupted jobs require rescan on next launch. Parser reports belong outside `DATA`, its project root, and the app workspace. If cloud-backed inputs are unavailable, make them locally available and retry. Do not bypass organization policy or delete live state to force a scan.

Production approval remains blocked until the complete 46-case + N01–N12 native release matrix, independent QA, owner-workspace migration, physical Excel checks, both-PC measurements, and explicit legacy-ticket dispositions are reconciled. No production merge or cutover is authorized by this candidate.

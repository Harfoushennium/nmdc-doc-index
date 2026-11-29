# Home PC live user simulation — 2026-11-29

Written by: Codex / ChatGPT
Role: physical test executor and receiving coordinator

Candidate source: `9b3ebda086c879cc1293faf34e36f9e05e5b50ab`, PR #54. Artifact 15302900047, hosted run 46242033745. Launch SHA-256: `378cb78639305c6fd912f8362ab237e5563ede9186f0b3774b37cdcb4b41dc3a`.

The owner identified Home PC and authorized the isolated candidate launch. These observations came from actual Windows clicks, typing and screenshots through Computer Use, rather than programmatic smoke tests.

| Action | Actual result |
| --- | --- |
| Native shortcut launch | Own NMDC window and empty Dashboard; no new Chrome or console window. |
| DATA picker cancel | Owned native picker appeared; Escape returned without selecting a folder. |
| DATA picker selection | Physically navigated the tree to the isolated read-only corpus. |
| Full scan | 56 sources; 40,494 staged events; zero review/blocking flags; zero approved events before explicit approval. Run `20261129T083502Z-ccb50023`. |
| Review note and restart | Exact typed test note survived title-bar close, confirmation, owned host/engine exit and restart. |
| Mixed file choices | Deferred a 289-event source; approval disabled while draft was unsaved. After Save and explicit approval confirmation, approved count was 40,205 = 40,494 − 289. Disposable workspace only. |
| Export consents | Pre-1900 date, unsupported-link and two-part split prompts appeared before native Save As. |
| Native Save As | Delivered local ZIP containing two XLSX parts and manifest. |
| Real Microsoft Excel | Both parts opened without observed repair prompts. INDEX sheet and native Table Design tools visible in each. |
| Actual source hyperlink | Clicking a native source-workbook link opened the correct local source register. Closed without editing or saving. |
| Search typing | Query entered physically and UI returned a match; semantic correctness not certified. |

## Open finding: HOME-UAT-EXPORT-01

After successful delivery of the export ZIP, the native app later displayed **“Export save timed out; close Save As and retry.”** Preserve this as an unresolved runtime finding. A delivered/openable file does not certify export-completion feedback. Private screenshot: `index-search-and-export-timeout.png` in the local evidence folder.

## Limits and next work

The attempted scan-cancel click did not execute before the scan completed, so cancellation remains NOT RUN. Save As cancel/overwrite/failure cases, document-target clicks, migration/recovery, DPI/settings breadth, repeated benchmarks and Work PC tests remain uncompleted. No full 46-case or N01–N12 acceptance claim is made. The owner redirected work to project-folder consolidation, then stopped Computer Use with Escape; no further UI input occurred in that turn.

The next owner-authorized slice moved the local test materials inside `development-testing/`, repaired worktrees/shortcuts and set the relocated candidate workspace to require rescan. Historical exports/evidence retain original absolute paths and must be regenerated before testing links after relocation. No source workbook was modified, and this record grants no merge/release approval.

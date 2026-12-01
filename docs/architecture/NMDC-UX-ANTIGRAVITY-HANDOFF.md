# Antigravity execution handoff — RC-NMDC-UX-001 v1.0

Written by: ChatGPT | Role: Product planner
Owner-directed implementation backlog; no merge/release authorization.

## Start here
1. Open [master specification #55](https://github.com/Harfoushennium/nmdc-doc-index/issues/55) and [revision contract](RC-NMDC-UX-001-v1.0.md).
2. Read AGENTS.md and the current #54, #29, #42 discussions; live-fetch branch HEAD and inspect unpublished local work. Baseline when drafted: c947df3ef3e8cd411729f9982efac1a02278950f, fix/native-desktop-review. This docs branch is not an implementation branch; do not reset the active checkout to it.
3. Execute T00 first. Reconcile existing tickets/features and preserve the working candidate. Report only genuinely unresolved consequential decisions; do not reopen settled design. Use controlled feature branches from reconciled baseline; incorporate contract documentation through normal PR workflow.
4. Implement the following tickets in dependency order; independent review and owner acceptance remain separate. No source DATA edits, autoapproval, merge or release.

| Ticket | Work | Depends |
|---|---|---|
| [#56 T00](https://github.com/Harfoushennium/nmdc-doc-index/issues/56) | Baseline reconciliation and delta | First |
| [#57 T01](https://github.com/Harfoushennium/nmdc-doc-index/issues/57) | Dashboard, source folders, shared grids | T00 |
| [#58 T02](https://github.com/Harfoushennium/nmdc-doc-index/issues/58) | Files, incremental processing and extraction coverage | T00/T01 |
| [#59 T03](https://github.com/Harfoushennium/nmdc-doc-index/issues/59) | Classification studio, multi-keyword rules, completeness | T00; integrate T01/T02 |
| [#60 T04](https://github.com/Harfoushennium/nmdc-doc-index/issues/60) | Review, approval and extraction issues | T02/T03 |
| [#61 T05](https://github.com/Harfoushennium/nmdc-doc-index/issues/61) | Excel latest INDEX and history, capacity planner | T00 schema/T04 |
| [#62 T06](https://github.com/Harfoushennium/nmdc-doc-index/issues/62) | Excel generation and safe existing-workbook updates | T05 |
| [#63 T07](https://github.com/Harfoushennium/nmdc-doc-index/issues/63) | Compact History, Settings, recovery | T00/T01; integrate T04/T06 |
| [#64 T08](https://github.com/Harfoushennium/nmdc-doc-index/issues/64) | AI Support Centre and extensible parser maintenance | T02/T04/T07 |
| [#65 T09](https://github.com/Harfoushennium/nmdc-doc-index/issues/65) | Integrated independent QA, packaging and handoff | T01–T08 |

## Reporting format (owner preference)
Keep the user-facing report brief and visual. Update the single existing AGENT COLLABORATION — CURRENT STATUS comment in place; include Written by, Role, active SHA, exact completed/remaining counts, blockers, next action and links to detailed evidence. No long command dumps in owner summary. Never invent progress. Each ticket needs actual acceptance evidence and a PASS/FAIL/BLOCKED/NOT RUN disposition. Do not close old tickets merely because this spec exists.

## Release boundary
Actual visible native Windows mouse/keyboard and real Microsoft 365 testing, both PCs, separate from automation/COM/UIA. Preserve 56-workbook canonical reference parity or explain genuine corpus changes. Follow AGENTS project-local development-testing and verified LATEST_PACKAGE rules. No final acceptance or production cutover without owner authorization.

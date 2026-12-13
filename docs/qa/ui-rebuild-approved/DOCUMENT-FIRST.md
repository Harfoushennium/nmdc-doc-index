# NMDC Document Index · 13 December 2026

**Decision — keep this candidate in review.** The December request for a new concept supersedes the earlier landing layout. Keep the approved business rules, preserve [REV04–32](mockups/README.md) and require fresh visual acceptance. The previous package at 8a2e78a remains a comparison build.

![Working register with illustrative documents in Chromium](candidate/Documents.png)

## Daily use

1. **Find a document.** Open Documents. Search by number or title, or narrow the list by project, group and discipline. Select a row to inspect its source and revision transactions. Full history is available from the same panel.
2. **Refresh the register.** New users start with source selection. Returning users choose Update index. Check which registers will be used. Review the proposed changes, resolve or defer issues, save decisions and approve. Check the resulting Documents list.
3. **Issue the workbook.** Choose Export to Excel, preview and save. Check the latest revision against the revision and transaction sheets. Keep the original when an update cannot preserve workbook features.

## What the reported defects require

Reviewed the accessible project conversations, repository requirements, tickets and comments through #72, and recovered design history. This is a grouped defect review. Closed, superseded or merged work alone cannot establish acceptance. Some original chat content is unavailable.

| History | Impact and response | Evidence or open check |
|---|---|---|
| #1–7 · profiling and extraction | Preserve source lineage and distinguish register versions from unrelated files within a project. Prevent duplicates without dropping independent registers. | New selection tests exercise two same-project files, superseded versions, missing internal dates and binary workbooks. Recheck ambiguous naming with real registers. |
| #8, #10–17 · workbook interface | Failed rescan, slow reset, broken mappings, table repair, empty tables, filtering, missing checkboxes and undo made Excel operation unreliable. | Desktop review replaces the old VBA controls. Verify unique named tables including empty results, hyperlinks, filtering, undo and reopen without repair on both installations. Legacy VBA fixes are outside this candidate. |
| #18–21 · lost edits and latency | Retain review notes across reload, block approval of unsaved or stale decisions, keep search responsive. | Browser and HTTP regression tests cover draft recovery and conflicts. Measure performance on each owner PC. |
| #22–31 · local consolidation | Keep originals unchanged, scan incrementally, isolate app data, retain explicit approval. | 56-workbook test yielded 40,494 events. Matching counts cannot prove every cell was interpreted correctly. |
| #32–45 · release recovery | Preserve migration and restoration, flag explanations, parser reports, mappings, saved views and release evidence. | Test restoration with real previous installations. Confirm coverage for 19 issue groups including 55 unidentified rows and 10 unmapped cells. One workbook still has unknown coverage. |
| #46–54 · Windows | Native folder picker, save confirmation, close, recovery and executable identity matter on the delivered build. | Automated packaged checks cover a subset. Test native dialogs, write permissions and shutdown on both machines. |
| #55–58 · R01–09 | Replace the setup-heavy landing page with Documents. Keep source setup separate. Excluding the latest file cannot bring back an older version. Unsupported binary workbooks cannot show Ready. | Check initial selection, update and fresh search. Test returning from fresh search with previous exclusions restored. |
| #59–60 · R10–18 | Keep classification separate from routine lookup. Show review impact. Prevent silent removals by excluding them from bulk acceptance and requiring a reason. | Custom hierarchy depth, alias suggestions, persistent undo and targeted correction still need work. |
| #61–62 · R19–23 | Latest document per row, separate revisions and transactions, links, export preview and backup. | Compare Documents with Excel. Verify large split outputs and update fidelity including user columns, formulas and links. A data-only copy cannot preserve all advanced workbook features. |
| #63–65 · R24–28 | Compact history, support evidence and controlled repairs. | Check restore and maintenance rollback. A diagnostic report is not an automatic repair. |
| #66–72 · design drift and wrong package | Verify the shipped assets against the reviewed source, capture first screen and approved register from the packaged application. | Owner visual acceptance and final release remain open. |

[Detailed requirements](../../architecture/RC-NMDC-UX-001-v1.0.md) · [Project dashboard](PROJECT-DASHBOARD.md) · [Validation PR](https://github.com/Harfoushennium/nmdc-doc-index/pull/72)

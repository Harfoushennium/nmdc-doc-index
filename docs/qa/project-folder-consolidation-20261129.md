# Project folder consolidation — 2026-11-29

Written by: Codex / ChatGPT
Role: owner-authorized local workspace organizer

The owner required all project-created development/testing files to live within the canonical project folder, with current documentation and latest package accessible at the root.

## Completed local layout

| Previous storage | Project-relative destination |
| --- | --- |
| External NMDC-UAT area | `development-testing/NMDC-UAT/` |
| External NMDC-acceptance area | `development-testing/NMDC-acceptance/` |
| Corrected native candidate package | `LATEST_PACKAGE/` |
| Remaining originals from partial move | `development-testing/relocation-originals/` (archive only) |
| Root generated outputs, archive and Python cache | `development-testing/root-history/` |
| Current documentation snapshot | `PROJECT_DOCUMENTATION/` |

`START_HERE.md` and `Start NMDC Desktop.lnk` provide root entry points. The shortcut uses the complete verified package and an explicit isolated workspace inside the project. The workspace's active DATA setting now names the relocated corpus and requires rescan.

The original root checkout retains the owner's pre-existing modified workbooks, extra workbook copy, skill checkout and source/build paths. A validated source-layout refactor was not part of this artifact relocation. The existing read-only DATA contract remains in force.

## Verification

- 8,107 UAT files, 884,667,579 bytes: every pre-move SHA-256 matched the consolidated copy.
- 736 older acceptance files: every pre-/post-move SHA-256 matched.
- Both identified external storage folders are absent after relocation.
- All three linked Git worktrees repaired and resolve inside the project; older worktree HEADs preserved.
- All 1,017 package manifest members match sizes and SHA-256 after moving to `LATEST_PACKAGE/`.
- All 56 source corpus hashes unchanged after physical Excel testing and relocation.
- Launch executable SHA-256 remains `378cb78639305c6fd912f8362ab237e5563ede9186f0b3774b37cdcb4b41dc3a`.
- Shortcut target exists and its explicit workspace is inside the project.

Local inventories, verification JSON, exports and private screenshots remain under `development-testing/` and are excluded from public Git. Windows initially stopped a partial move on protected/read-only content. The remaining files were copied and hash-verified; automatic approval rejected deletion of outside duplicates, so remaining originals were moved intact into the internal archive instead. No security settings were changed.

## Continuing work

Follow [the project folder policy](../agents/project-folder-policy.md) for all new outputs. Historical evidence remains verbatim; exports containing old absolute hyperlinks require regeneration. The native live simulator has an unresolved export timeout-feedback finding; see [Home PC simulation](home-pc-live-simulation-20261129.md). No package content was rebuilt, no physical post-move launch is claimed, and no acceptance, merge or release was authorized by this organization task.

## Owner-requested lean root follow-up

The owner found the first layout too cluttered. The complete original checkout, including its shared Git directory, was moved to `development-testing/repository/`; current source moved to `development-testing/source/`. All linked worktree pointers were repaired. Internal tracked source/build paths are unchanged within each checkout. The owner-facing root is no longer a Git checkout; its AGENTS entry point directs tools to the current worktree.

Current simulation artifacts moved to `development-testing/testing/`. Older generations were grouped under `development-testing/history/`, and inventories/checkpoints under `development-testing/admin/`. Root now contains exactly three directories (`development-testing`, `LATEST_PACKAGE`, `PROJECT_DOCUMENTATION`) and three files (`README.md`, `AGENTS.md`, `Start NMDC Desktop.lnk`). The previous root guide was preserved in history.

The four owner/legacy workbook hashes captured before the follow-up all match afterward. The launch shortcut targets the root candidate and the shortened project-local testing workspace. Active source selection now uses the current source checkout's DATA copy and requires rescan. Historical evidence paths remain unchanged by design.

Deletion of the verified duplicate tree was rejected by automatic approval with the message `blocked by policy`. Old/duplicate material therefore remains in the history folder; this follow-up improves organization and root clutter but does not claim disk-space reclamation. No alternate deletion mechanism was used.

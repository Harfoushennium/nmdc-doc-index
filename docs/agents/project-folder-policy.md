# Project folder policy

Owner instruction, 2026-11-29: keep all project-created files inside the canonical project folder, with development/testing material grouped together and documentation and the latest package accessible at the root.

## Placement

- `development-testing/`: linked worktrees, downloaded artifacts, package assembly, test workspaces, fixtures, evidence, temporary scripts, reference checkouts and historical test installations. Choose an absolute path beneath this folder before running a tool that creates files; set its output/temp/workspace arguments accordingly.
- `LATEST_PACKAGE/`: the latest hash-verified portable candidate, including its complete runtime. Candidate status and unresolved acceptance findings remain explicit.
- `PROJECT_DOCUMENTATION/`: current documentation snapshot for the owner. Keep source revision and refresh date in its index; preserve the tracked documentation in the active worktree as authoritative source.
- `START_HERE.md` and `Start NMDC Desktop.lnk`: root navigation and isolated test entry point.
- Existing tracked source/build/CI paths stay compatible until a separately validated source-layout refactor. Source `DATA/` remains read-only.

Do not create new project storage at drive roots or in unrelated user folders. Installed tools, shared skills and tool-managed caches remain managed by their host; they are not project deliverables.

## Cleanup and relocation

1. Inventory ownership, running applications, Git worktrees and source hashes before moving files. Preserve uncommitted owner work.
2. Move only identified project material into the layout above. Verify every file against a pre-move hash inventory. Preserve originals when removal is blocked.
3. Repair Git worktrees and executable shortcuts. Change active source settings to the relocated corpus and require a new scan. Preserve historical evidence verbatim: exported hyperlinks and recorded paths describe their original run and may need regeneration after relocation.
4. Verify all worktrees, full package manifest, launch target/arguments, source hashes and absence of the old outside folders. Record any remaining outside paths explicitly.
5. At each handoff, put generated files in `development-testing/`, refresh the root index/document snapshot, and publish the sanitized checkpoint. Keep raw workbooks, screenshots and local inventories out of public Git.

Completion means the known project-created storage has moved inside the project, hashes match, launch/worktree references resolve, and the root index identifies the latest candidate and unfinished acceptance work.

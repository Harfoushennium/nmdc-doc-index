# Project folder policy

Owner instruction, 2026-11-29: keep all project-created files inside the canonical project folder, with development/testing material grouped together and documentation and the latest package accessible at the root.

## Placement

- `development-testing/source/`: the current implementation worktree; run Git, build and test commands here.
- `development-testing/testing/`: current isolated workspace, private evidence and generated exports.
- `development-testing/repository/`: original checkout and shared Git storage; preserve the owner's uncommitted workbook changes and legacy inputs.
- `development-testing/admin/`: inventories, checksum verification and local checkpoint records.
- `development-testing/history/`: older installations, build generations, archived outputs and preserved duplicate originals. Use current source/testing for new work.
- Choose absolute project-local paths for tool outputs, temporary files and downloads before execution.
- `LATEST_PACKAGE/`: the latest hash-verified portable candidate, including its complete runtime. **Permanent owner instruction (2026-11-29):** always update `D:\NMDC\OneDrive - NMDC Group\Desktop\NPCC\AI PROJECTS\NMDC DOCUMENTS INDEX\LATEST_PACKAGE` with the latest verified package whenever a newer passing build is produced. Before replacing `LATEST_PACKAGE/`, verify the inner ZIP checksum, `desktop-build.json` (`host_kind: CANDIDATE`), and all `manifest.json` file hashes, archive the previous `LATEST_PACKAGE/` under `development-testing/history/`, confirm no `Launch.exe`/`NMDC.Engine.exe` process is running, and re-verify `Launch.exe`/`NMDC.Engine.exe` hashes after promotion. Candidate status and unresolved acceptance findings remain explicit; updating `LATEST_PACKAGE/` does not imply release or merge approval.
- `PROJECT_DOCUMENTATION/`: current documentation snapshot for the owner. Keep source revision and refresh date in its index; preserve the tracked documentation in the active worktree as authoritative source.
- Root `README.md` and `Start NMDC Desktop.lnk`: navigation and isolated test entry point. Root `AGENTS.md` routes agents to the active worktree's instructions.
- Keep the visible root limited to these three folders, README, launcher and agent instructions. Complete checkouts live beneath development-testing, preserving their internal source/build/CI paths. Source `DATA/` remains read-only.

Do not create new project storage at drive roots or in unrelated user folders. Installed tools, shared skills and tool-managed caches remain managed by their host; they are not project deliverables.

## Cleanup and relocation

1. Inventory ownership, running applications, Git worktrees and source hashes before moving files. Preserve uncommitted owner work.
2. Move only identified project material into the layout above. Verify every file against a pre-move hash inventory. Preserve originals when removal is blocked.
3. Repair Git worktrees and executable shortcuts. Change active source settings to the relocated corpus and require a new scan. Preserve historical evidence verbatim: exported hyperlinks and recorded paths describe their original run and may need regeneration after relocation.
4. Verify all worktrees, full package manifest, launch target/arguments, source hashes and absence of the old outside folders. Record any remaining outside paths explicitly.
5. At each handoff, put generated files in `development-testing/`, refresh the root index/document snapshot, and publish the sanitized checkpoint. Keep raw workbooks, screenshots and local inventories out of public Git.

Completion means the known project-created storage has moved inside the project, hashes match, launch/worktree references resolve, and the root index identifies the latest candidate and unfinished acceptance work.

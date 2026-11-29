# Native desktop window specification — NDW-NMDC-001 v1.0

Authoritative issue: https://github.com/Harfoushennium/nmdc-doc-index/issues/46

## Problem Statement

The owner wants NMDC Document Index to open as its own Windows application, like the CAD bathymetry converter, rather than launch a Chrome tab. The current packaged EXE launches an external browser and exposes a console. During live testing, the computer-use runtime also stopped because it could not verify the active Chrome URL. A native window addresses the requested delivery model; it must not be represented as a guaranteed fix for every automation-tool limitation.

## Solution

**Contract NDW-NMDC-001 v1.0 — owner requested 2026-11-29.** Make the normal portable Windows entrypoint a native desktop EXE containing the existing V2 interface. Follow the bathymetry project's Windows Forms/WebView2 host pattern, with a hidden packaged engine, owned native dialogs and controlled downloads. Keep the existing hybrid authoritative snapshots plus disposable SQLite read model, Staged Proposal, Review Draft, Review Decision and Approved Index semantics.

This is a bounded amendment to #32 / RP-NMDC-V2-001: the normal external-browser launch is replaced by an embedded desktop window. All unrelated requirements, acceptance obligations, both-PC gates and owner merge/cutover authority remain in force. Trace existing obligations through #34, #37, #38, #40 and #41. Do not replan the processing engine or reopen settled D1-D5.

Reference: https://github.com/Harfoushennium/CAD-bathymetry-dxf-converter/tree/54596cd8052f87b0e78e54553c4f24abd3015eb5/desktop
Use its host/build/DPI/preflight/lifecycle design as a reference; do not import bathymetry processing, operational files, project identity or irrelevant APIs. Check applicable licensing before copying source.

## User Stories

1. As the owner, I want to double-click Launch.exe and see an NMDC application window, so that I do not manage browser tabs.
2. As the owner, I want the current V2 screens preserved, so that the upgrade does not remove workflows.
3. As the owner, I want no visible command window, so that startup feels like a desktop application.
4. As the owner, I want an understandable startup failure, so that missing runtime/package files do not look like a frozen app.
5. As the owner, I want no automatic installation, elevation or browser fallback, so that corporate policy remains respected.
6. As the owner, I want to use a portable extracted folder, so that application installation is unnecessary.
7. As the owner, I want paths with spaces and Unicode to work, so that package/workspace location is flexible.
8. As the owner, I want a clearly isolated acceptance workspace, so that testing cannot change my active index.
9. As the owner, I want a native folder picker owned by the NMDC window, so that it stays visible and focused.
10. As the owner, I want cancel to leave configuration unchanged, so that opening a picker is safe.
11. As the owner, I want source paths validated by the engine, so that a native dialog cannot bypass source/workspace protection.
12. As the owner, I want Full Rescan and incremental scan inside the app, so that no external browser is required.
13. As the owner, I want visible progress and a responsive window, so that I can control long jobs.
14. As the owner, I want cancellation and retry to preserve staged and approved state, so that interrupted work is recoverable.
15. As the owner, I want file differences, choices and notes preserved, so that desktop packaging does not weaken review.
16. As the owner, I want unsaved/stale/conflicting review to block approval, so that the wrong proposal cannot be promoted.
17. As the owner, I want changes approved only through an explicit action, so that scans remain staging-only.
18. As the owner, I want physical typing, selected-column search, filters, sorting and saved views to work, so that the index is usable.
19. As the owner, I want rules, mappings, custom fields and appearance retained, so that configuration survives restart.
20. As the owner, I want parser-report, legacy-source and recovery pickers owned by the app, so that all workflows stay coherent.
21. As the owner, I want export to use a native Save As dialog, so that I choose each destination.
22. As the owner, I want export cancellation to leave no delivered partial output, so that failed saves are unambiguous.
23. As the owner, I want capacity/literal-link/date and partition consent preserved, so that desktop export cannot lose information.
24. As the owner, I want macro-free single-table Excel outputs with working links, so that Excel remains a reliable output.
25. As the owner, I want close and Exit to stop only the owned engine safely, so that no orphan writer remains.
26. As the owner, I want active jobs and pending draft saves handled before close, so that closing a window does not lose review input.
27. As the owner, I want second-writer refusal and crash recovery, so that multiple launches cannot corrupt state.
28. As the owner, I want the embedded interface confined to the local app, so that arbitrary websites cannot access the native bridge.
29. As the owner, I want a checksum-verified complete package and licenses, so that the candidate is reproducible and auditable.
30. As the owner, I want the same pinned package tested on work and home PCs, so that acceptance reflects both real environments.
31. As the owner, I want actual Excel and legacy migration checks retained, so that a new shell does not erase earlier release obligations.
32. As the owner, I want Antigravity to implement from linked specifications and tickets, so that it can resume without repeating this conversation.

## Implementation Decisions

- Native Windows Forms host with embedded WebView2; existing Python service packaged as a hidden child engine. Launch.exe is the owner entrypoint. An explicitly invoked engine/browser diagnostic mode may remain for regression tooling; it is not the normal experience or an automatic fallback.
- Match the reference dependency model: .NET Framework 4.7.2+ and installed Evergreen WebView2. No runtime or security-setting changes by the application. Detect missing dependencies before opening a writable engine and report the prerequisite clearly. A PC lacking prerequisites is BLOCKED, never a passing offline/clean-PC result.
- Pin the WebView2 SDK and verify its package hash; include required managed assemblies, x64 loader, DPI configuration and license/notice text. Existing processing dependencies remain pinned.
- Startup has bounded waits and actionable failures; authenticate only the exact ephemeral loopback engine endpoint with its per-run credential. Do not log session credentials in public evidence.
- Native bridge exposes a fixed allowlist for user-initiated path selection only; validate message origin, schema, request identity, cancellation and reentrancy. Engine validation remains authoritative. No arbitrary file/process/HTTP/command execution bridge.
- Keep non-app navigation, popups, frames and remote resource requests blocked. No automatic external website opening or permission grants.
- Owned dialogs cover DATA, report destination, legacy preview/remap and recovery ZIP selection. User-facing cancellation, invalid paths and unavailable inputs leave previous state intact.
- Exports retain engine preflight, exact approved snapshot and consent; route local export downloads through owned native Save As, including exception reports and consented partition archives. No silent link loss, unexpected external navigation or automatic opening of unsafe files.
- Window close and explicit Exit preserve Review Drafts and decisions; flush/await outstanding UI saves or refuse close with a clear reason. Active processing is cancelled safely or close is refused until it reaches a safe boundary. Do not force termination during normal operation.
- Host owns engine/process-descendant lifetime, detects engine failure and cleans up its own processes on crash without terminating unrelated applications. Preserve interruption recovery and one writer per workspace.
- Portable payload is immutable; user settings, authoritative records and embedded runtime profile use documented writable application locations. Never write into DATA or overwrite an existing workspace.
- Implementation starts from immutable PR #45 source, while existing #43-45, #29, #8 and production branches remain unchanged until owner-authorized integration. An existing local draft may be reviewed or selectively reused; it is not an accepted implementation.

## Testing Decisions

Primary seam: the actual packaged native entrypoint, through its owned UI, existing authenticated engine workflow and resulting on-disk state/export. Supplement with public engine/HTTP tests, a small pure host-policy harness and bridge roundtrips. Avoid tests that merely assert source strings or module presence.

Record PASS/FAIL/BLOCKED/NOT RUN per exact build and method:
- N01: fresh default EXE -> actual embedded Dashboard; no Chrome launch or console; isolated/default workspace selection.
- N02: missing runtime/engine/assets, occupied workspace, startup timeout/failure -> bounded useful failure and no orphan process.
- N03: owned DATA picker selection/cancel/invalid path -> safe configured source, read-only scan, correct Staged Proposal.
- N04: owned report/legacy/remap/recovery selection -> unchanged validation, new-workspace restore and explicit cancellation.
- N05: review notes/checkboxes/decisions -> dirty approval refusal, persistence across refresh and host restart, actual mixed approval only on test data.
- N06: physical typing/search/filters/sorting/paging/views/theme/DPI -> usable and persistent native interface.
- N07: empty/filtered/full/partitioned export -> owned Save As/cancel/overwrite behavior, correct snapshot, no partial/missing links or unsafe execution.
- N08: actual Excel -> repair-free one-sheet/one-table outputs, native types/leading zeros and safe source/document link clicks.
- N09: close/Exit during idle, draft save, active scan and engine failure -> safe bounded shutdown/refusal, persisted state and no orphan/second writer.
- N10: foreign-origin/navigation/frame/popup/malformed bridge/unauthorized API -> denied without mutation.
- N11: final Windows/Linux inherited and V2 regressions, packaged workflow, manifest/hash/licenses -> PASS on the published final source.
- N12: same pinned candidate on both owner PCs, repeated release benchmarks, actual legacy drill and complete prior 46-case matrix -> retained release gates.

Use synthetic isolated fixtures for negative cases and a read-only verified corpus copy for real scale. Programmatic WebView2 smoke is useful but is not physical mouse/keyboard UAT. Static/CI tests do not prove actual Excel clicks, clean-PC prerequisites or owner acceptance. Record source hashes, exact build/package/engine/runtime versions and sanitized evidence. Existing full-corpus benchmark ceilings are not waived by this upgrade.

Prior art: existing V2 public workflow/recovery/migration/export tests; inherited 286-test suite; packaged browser diagnostic tests; bathymetry native preflight/DPI/package/lifecycle tests. Independently review the final diff against both standards and this contract.

## Out of Scope

Engine rewrite, canonical SQLite migration, C++ rewrite, taxonomy invention, changing source workbooks, production migration/cutover, replacing Excel export semantics, cloud uploads, implementing arbitrary native filesystem access, automatic runtime installation, promising tool-policy bypass, modifying the bathymetry repository, closing legacy issues as superseded without owner agreement, or merging/releasing without explicit owner authorization.

## Further Notes

Antigravity is the intended implementation executor. Follow the child ticket dependency graph on one dedicated desktop-upgrade integration branch. Fetch live state before edits, publish attributed start/evidence/handoff checkpoints, and preserve all existing work. The owner requested specification and tickets after a local draft had begun; that draft is unreviewed WIP, not authority to skip tickets or acceptance. Independent review, actual both-PC acceptance and explicit final approval remain separate states.


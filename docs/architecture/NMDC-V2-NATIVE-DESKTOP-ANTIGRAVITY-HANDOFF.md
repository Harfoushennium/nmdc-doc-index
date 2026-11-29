# Antigravity handoff — native Windows desktop upgrade

Written by: Codex / ChatGPT  
Role: Specification author / handoff coordinator  
Date: 2026-11-29  
Workstream: `NDW-NMDC-001` / `CODEX-DESKTOP-001`  
Model/effort: NOT VERIFIED

## Start here

The owner requested an EXE with its own window like the bathymetry project, then
explicitly asked for specs/tickets so **Antigravity** can implement the upgrade.
The current task is this bounded desktop upgrade. Do not resume V1 Excel UI work,
replan the engine or treat the old browser candidate as the new native deliverable.

1. Read root AGENTS.md, continuity instructions, glossary and current V2 handoff.
2. Fetch live [spec #46](https://github.com/Harfoushennium/nmdc-doc-index/issues/46)
   and all six child issues, including comments and native dependencies.
3. Read the [spec mirror](NMDC-V2-NATIVE-DESKTOP-SPEC.md), original V2 release
   contract and [unreviewed draft report](../qa/native-desktop-draft.md).
4. Inspect the actual source/diff and live Git status; preserve all unpublished
   work and owner DATA/workbook edits. Publish an attributed start checkpoint.
5. Start at **#47**, audit the optional draft, then implement the dependency
   frontier. Every ticket requires actual acceptance evidence; none is complete.

## Baselines and isolation

| Purpose | Pin / branch |
|---|---|
| Immutable pre-upgrade baseline | PR #45, `63a523f4001727ecfd8fd34a9bf6edde48666440` |
| Dedicated upgrade branch | `feature/nmdc-v2-desktop-window`; live-fetch HEAD before edits |
| Optional draft source commit | `71086d845d1ceb455af91cfde8c1ef2b3b627109` |
| Frozen existing branches | PR #43 `54c919e8`, #44 `569b20a3`, #45 `63a523f4`; PR #29, PR #8 and production unchanged |
| Bathymetry reference | `54596cd8052f87b0e78e54553c4f24abd3015eb5` on its main branch |

The draft branch is shared handoff material, not accepted code. Use an isolated
checkout of the upgrade branch (or a ticket branch based on it), verify remote
HEAD and claim your work first. Do not modify frozen PR branches to integrate
this change. No production merge/cutover or legacy ticket closure is authorized.

Reference: [bathymetry native desktop design](https://github.com/Harfoushennium/CAD-bathymetry-dxf-converter/tree/54596cd8052f87b0e78e54553c4f24abd3015eb5/desktop).
Its host/build/DPI/preflight/lifetime design is relevant. Its processing engine,
UI domain/protocol and operational data are not part of this project. Review
licensing before copying implementation; no bathymetry repository edits requested.

## Ticket graph and next action

All tickets are labelled `ready-for-agent`. Blocked tickets are specified and
ready to understand, but cannot be completed ahead of their actual dependencies.
GitHub native dependency readback is the authority; the table is a human summary.

| Ticket | End-to-end deliverable | Blocked by |
|---|---|---|
| [#47](https://github.com/Harfoushennium/nmdc-doc-index/issues/47) | EXE -> embedded Dashboard -> safe idle Exit; startup/runtime/origin controls | None |
| [#48](https://github.com/Harfoushennium/nmdc-doc-index/issues/48) | Owned selection dialogs -> validated source/recovery workflow -> safe staged result | #47 |
| [#49](https://github.com/Harfoushennium/nmdc-doc-index/issues/49) | Native export preflight/Save As/cancel -> verified Excel output | #47 |
| [#50](https://github.com/Harfoushennium/nmdc-doc-index/issues/50) | Durable review/approval + jobs + safe native close/restart/crash recovery | #47, #48 |
| [#51](https://github.com/Harfoushennium/nmdc-doc-index/issues/51) | Verified native portable package, full regression/security/native evidence and instructions | #47, #48, #49, #50 |
| [#52](https://github.com/Harfoushennium/nmdc-doc-index/issues/52) | Same pinned package on both PCs; physical Excel/migration/benchmarks and owner dossier | #51 |

```mermaid
flowchart LR
  A[47 Native launch] --> B[48 Owned selection]
  A --> C[49 Native exports]
  A --> D[50 Review and lifecycle]
  B --> D
  A --> E[51 Package and regressions]
  B --> E
  C --> E
  D --> E
  E --> F[52 Both-PC acceptance]
```

## Fixed architecture and required behavior

- Native WinForms EXE with embedded WebView2 is the normal owner entrypoint;
  packaged Python engine runs hidden as an owned child. No Chrome tab, console,
  automatic runtime installer or external-browser fallback on normal launch.
- Existing .NET Framework 4.7.2+ / Evergreen WebView2 dependency model matches
  bathymetry. Check installed availability and fail clearly. No prerequisite
  installation, elevation, security changes or false clean-PC PASS.
- Keep the hybrid engine, canonical snapshots, disposable read model, source
  classification, lossless extraction, Staged Proposal / Review Draft / Review
  Decision / Approved Index boundaries and all prior guards unchanged in meaning.
- Native dialogs must remain owned and visible; backend validation remains
  authoritative. Cover DATA, reports, legacy preview/remap, recovery ZIP and
  export Save As/cancel. No arbitrary privileged native bridge.
- Window close must wait for outstanding draft/flag saves or explicitly refuse
  close; active jobs must stop at safe boundaries. Preserve one writer, crash
  recovery and cleanup of owned engine/workers only.
- Keep snapshot-bound export consent/partition/type/literal/link rules and real
  Excel verification. No embedded app or tooling change waives data integrity.

## What has actually been tested

The optional draft's six focused desktop tests passed, C# host compiled, frontend
syntax passed, inherited 286 tests passed in 37.355 seconds, and a separate
test-only host reached the actual WebView2 Dashboard with its native bridge and
authenticated owned-engine Exit. This is **programmatic smoke**, not physical UAT.

The full V2 suite attempt **failed** because its invocation omitted Playwright;
there is no clean full-suite result. CI still builds the old browser entrypoint
and omits the desktop bridge asset. Packaging/manifest/docs integration, test-host
rejection, physical native dialogs/downloads and both-PC tests are unfinished.
The current draft's title-bar close does not coordinate frontend save queues.
These are explicit gaps, not completed acceptance criteria. Full details and
commands are in the draft report. Do not ship a locally generated smoke binary.

## Implementation and evidence protocol

Use the installed `implement-spec` workflow if available, reading its complete
instructions and applying the project's stricter DATA/merge/acceptance rules.
Otherwise execute the same ticket graph sequentially with explicit checkpoints;
do not invent agents, test results or unavailable capabilities. Fresh codebase
exploration is needed only where the actual source/diff or evidence is unclear.

For each slice: reproduce the behavior, add outcome-based tests at the packaged
UI/engine/public-state seam, implement, verify, inspect the exact diff, commit,
push, read back remote SHA, then report actual acceptance items and remaining
limits. Mark independent review separately from implementer checks. Use existing
issue/PR dashboards and this workstream's attributed comments; no duplicate tracker.

Run the full V2 suite with its declared dependencies (including Playwright), all
inherited regressions, Windows/Linux CI, exact packaged engine and native host
checks, source hashes, malformed/foreign-origin/path/lifetime failures and actual
user-visible workflow. New native N01–N12 supplement the original 46 cases.
Release benchmark ceilings and repeated-trial rules remain unchanged.

Physical acceptance uses actual desktop mouse/keyboard and native Excel on both
PCs. Do not count headless/API/DOM/COM checks as physical UAT. If an automation
tool blocks input, record the exact capability failure and request the minimum
manual step; do not bypass its guard or promise the native shell fixes that tool.
Keep raw screenshots, operational documents, paths and credentials local; publish
sanitized counts, statuses, artifact hashes and evidence IDs only.

## Ready-to-paste Antigravity task

> Implement NDW-NMDC-001 from GitHub spec #46 and native sub-issues #47–#52 in
> Harfoushennium/nmdc-doc-index. Read the native desktop Antigravity handoff on
> feature/nmdc-v2-desktop-window and live-fetch all issues/dependencies first.
> Start with #47; the Codex draft at 71086d8 is unreviewed optional input, not
> completed work. Follow the bathymetry WinForms/WebView2 reference while retaining
> the NMDC engine/data/approval model. Complete and verify each unblocked vertical
> slice, publish checkpoints and exact remote SHAs, then produce a verified native
> Windows candidate. No DATA edits, frozen-PR changes, production merge/cutover,
> self-certified independent review or invented both-PC/Excel acceptance. Stop only
> the cases that genuinely require unavailable owner input and continue safe work.

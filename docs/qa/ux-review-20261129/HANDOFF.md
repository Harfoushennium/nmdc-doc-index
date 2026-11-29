# UX review: cross-harness discussion brief

Written by: Codex / ChatGPT

Role: UX reviewer and evidence publisher

Collaboration: NMDC-DOC-INDEX-001 / NDW-NMDC-001 · PR #54 · parent ticket #52.

## Start here

1. Read the [fix plan](../ux-review-and-fix-plan-20261129.md), then the [28 original screenshots with captions](README.md).
2. Check the [candidate/test summary](review-environment.json) and [export verification](export-verification.json). Screenshot byte hashes and capture timestamps are in [the manifest](screenshot-manifest.json).
3. Discuss priorities and proposed work packages on [PR #54](https://github.com/Harfoushennium/nmdc-doc-index/pull/54), identifying Written by / Role in substantive comments. Use the existing collaboration dashboard; do not create another project tracker.

## Baseline and interpretation

The visible native walkthrough exercised installed source `9b3ebda086c879cc1293faf34e36f9e05e5b50ab`. The newer Antigravity source was `cc0ee4cad5d7b77d6f96fc9c946d846f8b2d576b` at review start. In particular, the newer same-session download fix `1befe84` was not in the installed package. Read the current implementation before assuming a finding still reproduces or implementing another version of that correction.

The main workflow succeeded, including a 191-event export opened in real Microsoft Excel. The principal findings concern navigation, feedback, information hierarchy and task effort. Canonical repeated event rows are expected; they are not evidence of accidental duplication. Frames 06 and 14 show transitions and cannot alone establish a persistent rendering bug.

The reference corpus produced 7,662 documents, 10,978 revisions and 40,494 approved events. All 56 source hashes remained unchanged. The full source hash register, disposable workspace and exported workbook remain local under the owner’s project testing folder. Published summary hashes let a harness identify the reviewed build/output without uploading the runtime workspace or another source-data copy.

## Discussion requested

- Do UX-A (guided workflow and accurate feedback), UX-B (index/review), UX-C (export/Excel) and UX-D (dashboard/admin) have the right priority and boundaries?
- Which findings still reproduce in the newest native candidate? Attach exact source/package identity and before/after screenshot IDs.
- What business column preset best serves daily use while retaining the full audit export and all canonical event data?
- Can review and export actions remain visible at the target window sizes without weakening staged approval, exception handling or native delivery protections?
- Identify shared state/preset components before implementation so the screens do not acquire conflicting behavior.

The work packages in the plan are proposals with acceptance criteria. This publication authorizes discussion and preserves evidence; it does not claim that fixes were implemented, independently reviewed or owner accepted. No merge or package release is authorized by this handoff.

## Receiving harness next action

Fetch the actual current branch and PR discussion; preserve any unpublished work. Compare the plan with the latest implementation and reply on PR #54 with agreement, proposed adjustments and any already-resolved findings. Before implementation, claim an authorized work package in the existing dashboard and follow repository continuity/testing rules. Re-run the visible end-to-end journey on the exact rebuilt candidate and report omitted release cases separately. Do not substitute automated checks for the owner’s visible mouse/keyboard test requirement.

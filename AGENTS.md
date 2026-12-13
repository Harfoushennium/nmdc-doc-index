# AGENTS.md — NMDC Document Index Handoff Guide

## Active V2 execution — read first

On the V2 integration branch, the active owner-authorized work is standalone production readiness, not V1 Excel stabilization. **Codex: begin with [the current execution handoff](docs/architecture/NMDC-V2-CODEX-HANDOFF.md), [the approved release contract](docs/architecture/NMDC-V2-FINAL-RELEASE-PLAN.md), GitHub spec #32, tickets #33–41 and draft PR #29.** Live-fetch PR #29 and migration preview PR #42 before changes. D1–D5 are settled. The earlier Excel branch/PR #8 remains a legacy reference and rollback path; do not modify it. Older project documents retain requirements/provenance but the approved V2 plan governs delivery sequencing. No production merge, cutover, or final approval without explicit owner authorization. Codex is the assigned implementation executor; use actual test evidence and the existing collaboration dashboard, and disclose unavailable independent review/owner PC access.

## 1. Why this file exists

This repository is intended to be worked on by multiple LLM/agent sessions over time. This file tells a fresh agent what to read, what is already decided, what is still pending, and how to continue without re-inventing the project or asking the user to repeat settled requirements.

## 2. Required reading order

Before proposing or changing implementation, read:

1. `README.md`
2. `ANTIGRAVITY_HANDOFF.md` when PR #8 stabilization is active
3. `PROJECT_SPEC.md`
4. `USER_PRODUCT_REQUIREMENTS.md`
5. `CLASSIFICATION_MODEL.md`
6. `RELEASE_ACCEPTANCE_TEST_PLAN.md`
7. the current open collaboration PR and its complete discussion, if one exists
8. the actual current repository tree and changed files

Treat GitHub as the source of truth for implementation state.

## 3. Project mission

Build a deterministic, repeatable document-indexing pipeline for the Excel project deliverable registers in `DATA/`.

The pipeline must consolidate relevant records into one normalized master dataset while preserving:

- Source Family (`METHODS` / `TECH`);
- document classification hierarchy;
- document numbers/titles;
- all revisions;
- all submission/response/event rows;
- source hyperlinks where available;
- original worksheet/section identity;
- traceability back to source workbook/cell;
- explicit warnings for anything that could not be processed safely.

Routine refresh must not depend on an LLM.

## 4. Roles and authority

Planned Collaboration ID: `NMDC-DOC-INDEX-001`

### User

- Product owner and final decision maker.
- Approves architecture changes and merges.

### ChatGPT

- May act as planner, architect, implementer, or reviewer according to the active PR.
- Must state its active role in important PR comments.
- Reviews actual diffs, tests and generated outputs rather than relying only on reports.
- Must not claim owner approval or merge authority.

### Hermes

- May act as implementer/executor when assigned through the active collaboration.
- Must follow the current agreed specification and identify its role in important PR comments.
- Must not approve its own work when independent review is required.
- Must not merge unless the user explicitly authorizes it.

### Antigravity IDE

- Current stabilization implementer/test environment for PR #8 when assigned by the owner.
- Must run the real Microsoft Excel simulation described in `ANTIGRAVITY_HANDOFF.md`.
- Must not treat static tests or green CI as owner acceptance.
- Must not merge or approve its own work.

### GitHub

- Source of truth and communication/audit bridge.
- Implementation should occur through a feature branch and PR once collaboration starts.

Independent review may be requested by the owner, but is not automatically required for every phase. The active PR dashboard records the current role and review arrangement.

## 5. Current status

**Cycles 1–3 and the incremental staged-approval engine are implemented and merged.**

Merged sequence:

- PR #3 — approved Cycle 1 profiler integration;
- PR #4 — Classification Model v2;
- PR #5 — Cycle 2 sentinel lossless extractor;
- PR #6 — Cycle 3 full extraction and conflict controls;
- PR #7 — incremental update and staged approval engine.

Current active work is PR #8, branch `08-excel-user-interface`, for the Excel-only user interface and engine-integration layer. Its current PR title/status and the single `AGENT COLLABORATION — CURRENT STATUS` dashboard comment are authoritative. Do not assume the HEAD or review state from this file; live-fetch the PR first.

The packaged Windows path exists, but PR #8 is **not accepted** because the owner has reproduced Excel UX/runtime regressions. Follow `ANTIGRAVITY_HANDOFF.md` for the mandatory stabilization and real-Excel simulation gates. The future document-folder/hyperlink scanner must not begin before the core Excel/runtime path is proven.

## 6. Non-negotiable technical rules

### 6.1 DATA is read-only

Never edit, unmerge, repair, resave or normalize source workbooks in `DATA/`.

### 6.2 Preserve merged-cell semantics

Do not use blind fill-down.

A merged document cell can span multiple revision rows. A merged revision cell can span multiple event/transaction rows.

The logical hierarchy is:

```text
PROJECT -> DOCUMENT -> REVISION -> EVENT/TRANSACTION
```

The extractor must inherit merged values only within the exact source merge range.

### 6.3 Row granularity

The normalized canonical dataset is lossless:

> one row per event/transaction for one revision of one document.

Pivot helper flags/keys are used to derive one-row-per-document or one-row-per-revision views.

### 6.4 Hyperlinks

Preserve source hyperlinks where available, including native Excel hyperlinks and usable `HYPERLINK(...)` formulas.

If a hyperlink cannot be preserved, report it.

### 6.5 Duplicate/superseded files

Do not combine historical versions of the same logical register.

For a confirmed version group:

- select the newest source using the trustworthy source modified date;
- exclude older versions;
- do not recover older revisions/events from superseded files;
- report the selection decision.

Do not confuse "same project" with "same logical register". One project may contain several legitimate registers.

### 6.6 File modified dates

Do not assume Git checkout filesystem mtimes are original file modified dates.

Prefer original workbook/core-document modified metadata where accessible. Use a documented fallback and warning when it is unavailable or unreliable.

### 6.7 Classification

Normalized hierarchy:

`Source Family -> Discipline -> Category -> Subcategory`

Classification must be configuration-driven. See `CLASSIFICATION_MODEL.md`.

Do not hard-code NMDC taxonomy labels throughout parser logic.

Unknown/ambiguous inputs must remain visible as warnings/`UNCLASSIFIED` rather than being silently forced to a guessed category.

### 6.8 Original context

Always preserve original worksheet and section identity separately from normalized classification.

### 6.9 Encrypted files

Encrypted/unreadable files must be explicitly reported.

A password-assisted reprocessing path is required later, but credentials must never be committed to this public repository.

### 6.10 No silent data loss

Every selected source row/block must be explainable as one of:

- extracted;
- structural/header/blank and intentionally ignored;
- explicitly excluded by rule;
- warning/error requiring review.

No unexplained row loss is acceptable.

## 7. Classification governance

`CLASSIFICATION_MODEL.md` defines Classification Model v1.

The implementation should ultimately use an editable table such as:

`config/classification_rules.csv`

A non-programmer should be able to change aliases and normalized classification results without editing Python.

Cycle 1 may discover additional aliases or subcategories, but Hermes must propose them through the PR/report. Do not silently invent new business taxonomy without review.

## 8. Default exclusions

Default exclusion classes include:

- templates/format workbooks;
- reference/prerequisite matrices;
- installation-aid registers unless explicitly enabled later;
- personal/status trackers;
- temporary Excel files;
- support/administrative sheets;
- verified duplicate/alternate worksheet views;
- superseded workbook versions.

All exclusions must be reported with reasons.

## 9. Known planning observations

The following issues were observed during pre-implementation analysis and should be treated as test cases, not assumptions to ignore:

- historical Methods workbooks use vertically merged cells to represent one document across multiple revisions;
- some revision cells are themselves merged across multiple submission/response events;
- worksheet names vary significantly between projects;
- TECH includes multiple disciplines and document types rather than only Procedures/Sketches/Drawings;
- a protected/encrypted `2722 Deliverable.xlsx` was observed and must not be silently skipped;
- some projects have multiple source versions; newest-only selection is required;
- duplicate/alternate worksheets can exist inside a selected workbook;
- at least one historical worksheet appeared to contain a project number inconsistent with the source workbook, motivating `PROJECT_MISMATCH` validation.

Do not hard-code these individual filenames/observations as the only cases. Build generic logic and use them as sentinel tests.

## 10. Expected implementation style

Prefer:

- Python;
- deterministic parsing;
- explicit configuration;
- small testable modules;
- CSV/JSON/Markdown profiler outputs;
- unit/integration tests using representative workbook fixtures or safe source reads;
- clear warnings and reason codes;
- reproducible output ordering;
- minimal runtime dependencies.

Avoid:

- runtime LLM classification;
- opaque heuristic guessing;
- source workbook mutation;
- silent exception swallowing;
- one giant project-specific script full of special cases;
- treating successful execution as proof of data completeness.

## 11. Planned implementation sequence

1. ✅ Cycle 1 — read-only Source Profiler.
2. ✅ Classification Model v2.
3. ✅ Cycle 2 — sentinel lossless extractor.
4. ✅ Cycle 3 — full selected-source extraction and reconciliation.
5. ✅ Incremental update and staged approval engine.
6. 🔄 Excel-only UI and engine-integration contract (PR #8).
7. ⏳ Production `.xlsm`, packaged Windows engine, and Microsoft Excel end-to-end validation.
8. ⏳ Future document-folder scan and hyperlink enrichment, only after the core product is stable.

Do not skip directly to a later cycle unless the user and planner explicitly change the plan.

## 12. PR/review expectations

PR titles use the exact format:

`[SEQ][STATUS] Title`

- `SEQ` is the actual GitHub PR number.
- Active status flow: `DRAFT -> REVIEW -> CHANGES -> REVIEW -> READY -> MERGED`.
- Use `BLOCKED` when applicable.

Maintain one human-readable top-level comment headed `AGENT COLLABORATION — CURRENT STATUS` and update it in place. Every important PR comment must identify:

- `Written by`
- `Role`

Implementation reporting is role-based; it is not restricted to Hermes. A useful implementation/status report includes:

- Collaboration ID;
- cycle number;
- implementation summary;
- files changed;
- commands/tests run;
- output artifacts generated;
- warnings/known limitations;
- any proposed changes to requirements/taxonomy;
- exact commit SHA.

The reviewer should verify the actual repository state, diff, test results and generated outputs rather than trusting the report alone.

## 13. Merge policy

No agent may assume merge permission.

A review result may say the implementation is acceptable, but **the PR must not be merged unless the user explicitly authorizes it**.

## 14. How a fresh LLM should resume

If you are a fresh LLM/agent arriving at this repository:

1. Read the required documents listed in Section 2.
2. Inspect the current repo/PR state from GitHub.
3. Determine the current collaboration cycle from the PR discussion and repository artifacts.
4. Continue from the last accepted state; do not re-ask the user for requirements already recorded here.
5. If implementation and documentation conflict, stop and surface the conflict to the planner/user rather than guessing.
6. If no collaboration PR exists, inspect the merged history and current product status to plan the next numbered phase; do not restart a completed cycle.


## 15. Repository cleanliness

Generated validation outputs are not repository source. The `outputs/` directory is ignored and must be regenerated from `DATA/` when tests require it. Do not commit profiler/sentinel/full-extraction CSV, JSON, or report snapshots. Keep source code, configuration, tests, documentation, workbook base chunks, and read-only `DATA/` in the repository.

## 16. Agent skills

The complete published Matt Pocock collection is vendored in `.agents/skills/` for repository-based skill discovery. Read `docs/agents/matt-pocock-skills.md` for the catalog and browser usage. Engineering workflow configuration is in `docs/agents/issue-tracker.md`, `docs/agents/triage-labels.md` and `docs/agents/domain.md`.

When the user explicitly selects a skill by name, or supplies `/name`, `$name` or `@name` as text, load the matching `.agents/skills/<name>/SKILL.md` in full and follow its applicable supporting references. Natural-language selection such as `Use the grill-me skill` works when a browser intercepts command syntax. Preserve the upstream invocation policies; do not silently substitute an approximate workflow.

Existing repository rules and the user's authorized scope govern all skill actions. Skills do not grant merge permission, waive owner acceptance, authorize future product phases or allow changes to DATA. Use available tools honestly; report unavailable capabilities rather than inventing execution, test results, reviews or subagents.


## Project-local storage

For project file creation, testing, packaging, cleanup or handoff, follow docs/agents/project-folder-policy.md. Keep project-generated worktrees, artifacts, test workspaces, evidence and scratch files beneath the canonical project's development-testing folder. **Permanent owner rule:** always update the root `LATEST_PACKAGE/` folder (`D:\NMDC\OneDrive - NMDC Group\Desktop\NPCC\AI PROJECTS\NMDC DOCUMENTS INDEX\LATEST_PACKAGE`) with the latest hash-verified passing package (archiving the prior package under `development-testing/history/` and verifying manifest/binary checksums before and after replacement). Keep current owner documentation accessible at the project root. Use explicit project-local output/temp paths; preserve DATA and owner edits.

## Current project landing and visual evidence
At every material development checkpoint, maintain the project dashboard with source revision, approved requirements, current actual screenshot gallery, verified package links and separate CI, independent and owner acceptance. Preserve historical screenshots and builds; distinguish prototype and accepted installer. Use synthetic fixtures only for published captures; keep credentials, private knowledge and operational source data out of public documentation. No change to merge/release approval or DATA protection.

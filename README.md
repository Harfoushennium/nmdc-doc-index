# NMDC Document Index

**Build a lossless, searchable index of engineering document registers.**

[Interactive prototype ZIP](https://github.com/Harfoushennium/nmdc-doc-index/raw/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/NMDC_Interactive_Mockup.zip) · [Rebuild dashboard](https://github.com/Harfoushennium/nmdc-doc-index/blob/feature/nmdc-ui-rebuild-approved/docs/qa/ui-rebuild-approved/PROJECT-DASHBOARD.md) · [Development PR](https://github.com/Harfoushennium/nmdc-doc-index/pull/69) · [Issues](https://github.com/Harfoushennium/nmdc-doc-index/issues) · [Specification](PROJECT_SPEC.md)

## Downloads

| Latest development / testing | Latest published application release |
| --- | --- |
| [**Latest listed Windows candidate**](https://github.com/Harfoushennium/nmdc-doc-index/actions/runs/46598538974/artifacts/15463116659) · [Rebuild prototype ZIP](https://github.com/Harfoushennium/nmdc-doc-index/raw/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/NMDC_Interactive_Mockup.zip) | No published application release yet · [Release history](https://github.com/Harfoushennium/nmdc-doc-index/releases) |

Windows candidate from `35a8c6729fc91c15525af0c53d49a7ef0c49588d`, predating controlled rebuild. Outer and nested archive CRC checks passed 4 December 2026; CI artifact expires 1 March 2027. Prototype is design evidence, not accepted production.

> [!IMPORTANT]
> Reconstructed prototype, not an approved production application. Original approved mockups and production conformity remain distinct; the historical prototype ZIP was recorded in Git but its bytes have not been independently checked in this pass.

## See the application

The following are previously recorded synthetic-data browser captures of the reconstructed prototype at [bf94917](https://github.com/Harfoushennium/nmdc-doc-index/commit/bf949170a4a1793ff618671592bfe0de83661b50), not a claim about the current native build. The project dashboard records pending conformity and acceptance.

### Dashboard

![Dashboard](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/01-dashboard.jpg?raw=true)

### Folder selection

![Folder selection](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/02-folder-picker.jpg?raw=true)

### Classification

![Classification](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/04-classification.jpg?raw=true)

### Classification rules

![Classification rules](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/05-classification-rules.jpg?raw=true)

### Review decisions

![Review decisions](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/06-review.jpg?raw=true)

### Results preview

![Results preview](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/09-results-preview.jpg?raw=true)

## What it does

| Workflow | Capability |
| --- | --- |
| 1. Discover | Select source registers and identify files and revisions |
| 2. Classify | Apply configurable rules and record unresolved classifications |
| 3. Review | Retain source traceability, revision and transaction history |
| 4. Export | Create a searchable Excel index, subject to validation |

## Get started

Download the earlier Windows candidate or the rebuild prototype separately. Keep source workbooks read-only. The prototype is for design review only.

## Project workspace

[Agent handoff](AGENTS.md) · [Classification model](CLASSIFICATION_MODEL.md) · [Product requirements](USER_PRODUCT_REQUIREMENTS.md) · [Development issues](https://github.com/Harfoushennium/nmdc-doc-index/issues)

Use GitHub Issues, preserve read-only source workbooks, track decisions and implementation separately, and retain independent QA and owner merge authority. Never publish confidential client data in screenshots.

<details><summary><strong>Original technical documentation and baseline requirements</strong></summary>

# NMDC Document Index

## Purpose

This repository will build and maintain a consolidated, searchable index of NMDC project deliverable registers stored as Excel workbooks under `DATA/`.

The source workbooks are historical working files and are not consistently structured. They contain merged cells, inconsistent worksheet names, multiple revisions and submission/response events for one document, duplicate/superseded workbooks, hyperlinks to source documents, templates/reference sheets, and some protected/encrypted files.

The goal is to create a **lossless, repeatable and auditable indexing pipeline** that converts these workbooks into one normalized master dataset suitable for Excel filtering, PivotTables and document lookup.

## Source folders

The top-level source classification is defined by the folder structure:

- `DATA/METHODS/` — Methods/Offshore Support deliverables.
- `DATA/TECH/` — Technical/Engineering deliverables.

The pipeline must preserve this folder classification as `Source Family`.

## Key requirements

1. **Never modify source workbooks.** `DATA/` is read-only input.
2. Preserve every document, revision and event/transaction that exists in the selected source workbook.
3. Correctly interpret vertically merged cells. A merged document cell may span several revisions, and a merged revision cell may span several submission/response events.
4. Preserve usable hyperlinks contained in the source Excel files.
5. Keep the master data PivotTable-friendly, including helper flags that allow the same dataset to show:
   - one row per document;
   - one row per revision; or
   - the complete event history.
6. Preserve both normalized classifications and the original worksheet/section names.
7. Classification must be **configuration-driven**, not hard-coded in Python.
8. When several files are versions of the same logical register, use only the newest version according to the source modified date. Do not recover data from superseded versions, to avoid duplication.
9. Unknown workbook/sheet structures or uncertain classifications must generate explicit warnings and must never be silently skipped.
10. Protected/encrypted workbooks must generate a warning and support password-assisted reprocessing without storing passwords in the public repository.
11. Routine refreshes must be deterministic and must not require an LLM.

## Planned output

The final user-facing deliverable will be:

- `NMDC_DOCUMENT_INDEX.xlsx`
  - one visible worksheet: `INDEX`
  - Excel Table and filters
  - frozen header
  - preserved document hyperlinks
  - normalized classification columns
  - PivotTable helper keys/flags

A machine-reviewable companion output will also be generated:

- `NMDC_DOCUMENT_INDEX.csv`

Validation/profiling reports will be generated so that no source is silently omitted.

## Normalized hierarchy

The agreed hierarchy is:

`Source Family -> Discipline -> Category -> Subcategory`

Examples:

- `METHODS -> OFFSHORE INSTALLATION -> PROCEDURE -> INSTALLATION PROCEDURE`
- `METHODS -> MARINE OPERATIONS -> DRAWING -> ANCHOR PATTERN`
- `TECH -> PIPELINE & CABLE -> DOCUMENT -> ANALYSIS REPORT`
- `TECH -> NAVAL & MARINE -> DRAWING -> DP SETUP PLAN`

The exact mapping rules and aliases are documented in [CLASSIFICATION_MODEL.md](CLASSIFICATION_MODEL.md).

## Architecture

```text
DATA/
  METHODS/
  TECH/
      |
      v
Source profiler
  - inventory
  - workbook metadata
  - duplicate/version selection
  - sheet/header discovery
  - merge/hyperlink discovery
      |
      v
Lossless extractor
  - merge-aware inheritance
  - document/revision/event hierarchy
  - hyperlink extraction
      |
      v
Classification + normalization
  - table-driven rules
  - folder/sheet/section/title/doc-number context
      |
      v
Validation gate
  - no unexplained row loss
  - warnings for encrypted/unknown inputs
      |
      +--> NMDC_DOCUMENT_INDEX.csv
      +--> NMDC_DOCUMENT_INDEX.xlsx
```

## Current project status

**Status: planning/specification complete; implementation has not started.**

The next implementation step is **Cycle 1: Source Profiler**. The profiler is read-only and must produce inventory, workbook profile, source-selection and classification-discovery reports before the final extractor is implemented.

See [PROJECT_SPEC.md](PROJECT_SPEC.md) for the full implementation specification and [AGENTS.md](AGENTS.md) for LLM/Hermes handoff rules.

## Collaboration model

Planned Collaboration ID: `NMDC-DOC-INDEX-001`

- **User** — owner and final decision maker.
- **ChatGPT** — planner/architect and independent reviewer.
- **Hermes** — implementation agent, preferably using a low-cost model.
- **GitHub PR** — source of truth and communication/audit bridge.

Hermes must not approve its own work. No merge is allowed unless the user explicitly authorizes it.


</details>

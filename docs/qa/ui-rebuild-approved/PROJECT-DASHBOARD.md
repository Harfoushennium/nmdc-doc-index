# NMDC Document Index

**13 December · Grouping columns**

The owner clarified R10–15. Keep extraction classifications, source rules and project identity overrides out of the user editor. Preserve their engine logic. Show only user-created columns here. The main path is Add column → name → text and group pairs → Preview matches → Save column. Offer Work type, Asset and Deliverable as optional starting points. More options retains advanced user columns and previous keyword configurations. Approved snapshots keep their existing values until the next scan and approval. Check that the register filters, document details and Excel INDEX agree.

**13 December · Document-first redesign** · [Review the requirements, bugs and remaining risks](DOCUMENT-FIRST.md)

![Search and inspect approved revisions](candidate/Documents.png)

### Earlier desktop checkpoint

**Desktop implementation candidate · 13 December 2026**
[Windows builds and checks](https://github.com/Harfoushennium/nmdc-doc-index/actions/workflows/nmdc-v2-standalone-candidate.yml) · [Previous checkpoint](https://github.com/Harfoushennium/nmdc-doc-index/commit/259c7648d6a1663a676c341ab17c2c0c73b59ff3) · [Workflow requirements](../../architecture/RC-NMDC-UX-001-v1.0.md)

Use the build matching this branch's commit. The prototype ZIP below belongs to the design archive.

| Scope | Implemented and checked locally | Still to verify or complete |
|---|---|---|
| R01–06 | Resizable navigation, Ctrl+K, stage gating, source reset and restore, staged totals, project search | Full REV04.5 visual comparison and keyboard audit |
| R07–09 | Workbook filters, undo/redo, measured progress, evidence for unmatched rows | 19 review flags, including 55 unidentified rows and 10 unmapped cells. One workbook has unknown coverage. |
| R10–15 | Two-column studio, clickable values, missing-value review, decision retention and ordering | Custom hierarchy depth, alias suggestions and persistent undo |
| R16–18 | Group-level change impact, explicit deferral, issue evidence and save-before-approval | Review outstanding source exceptions and verify targeted repair navigation |
| R19–23 | Revision explorer, three-table workbook, export previews, large-output checks and native workbook selection code | Physical Excel links, update fidelity, high-volume splits and both Windows PCs |
| R24–28 | Filtered history export with delivery tracking, settings, recovery and local report workflows | Full maintenance rollback and owner acceptance |

**Local evidence** — 286 engine checks passed, 129 V2 checks passed and two Windows-only checks skipped. The read-only benchmark covered 56 workbooks and 40,494 unique events. Full and incremental results matched. Source hashes were unchanged. Structural Excel validation passed. These checks do not establish complete semantic extraction. Independent source review covered the earlier checkpoint's workflow, CSV tracking and browser exports. Final native acceptance remains open.

**Real application in Chromium, synthetic fixtures**

![Dashboard](candidate/Dashboard.jpg)

[Dark mode](candidate/Dark.jpg) · [Classification](candidate/Classification.jpg) · [Review](candidate/04-review-detail.png) · [Document history](candidate/Explorer.jpg) · [Excel preview](candidate/14-excel-preview.png)

## Design archive

**Reconstructed prototype · Design review**

Evidence checked 3 December 2026.

## Progress at a glance
- ✅ Prototype source available
- ✅ Six actual screenshot references
- ○ Exact visual conformity pending
- ○ Native application acceptance pending

## Download
[Download interactive prototype ZIP](https://github.com/Harfoushennium/nmdc-doc-index/raw/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/NMDC_Interactive_Mockup.zip)

Extract and open index.html. Prototype only; binary integrity not independently verified.

## Screenshots
Actual reconstructed prototype; synthetic data, not native production UI.

![Dashboard](mockups/screenshots/01-dashboard.jpg)

### Additional prototype screens

![Classification](mockups/screenshots/04-classification.jpg)

![Results preview](mockups/screenshots/09-results-preview.jpg)

![Folder selection](mockups/screenshots/02-folder-picker.jpg)

![Classification rules](mockups/screenshots/05-classification-rules.jpg)

![Review decisions](mockups/screenshots/06-review.jpg)

## Next step
Compare the prototype to the approved mockups and verify production integration.

## Explore project details

<details><summary>Source checkpoint and provenance</summary>

**Reconstructed interactive prototype, not an accepted production build.** Source: [bf94917](https://github.com/Harfoushennium/nmdc-doc-index/commit/bf949170a4a1793ff618671592bfe0de83661b50) · feature/nmdc-ui-rebuild-approved · checked 2026-12-03.

</details>

<details><summary>Download</summary>

[Prototype ZIP](https://github.com/Harfoushennium/nmdc-doc-index/raw/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/NMDC_Interactive_Mockup.zip) — 2,265,087 bytes in Git tree. [Launch instructions](mockups/README.md): extract and open index.html. This is a synthetic demonstration; archive byte verification, production package and owner acceptance are separate gates.

</details>

<details><summary>Current visual evidence</summary>

Three previously inspected screenshots from the reconstructed prototype (1363 × 936 browser viewport, full-page heights vary). Source revision above, synthetic data; native production appearance not verified. [Full screenshot register](mockups/screenshots/README.md).

![Dashboard](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/01-dashboard.jpg?raw=true)

![Classification studio](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/04-classification.jpg?raw=true)

![Results preview](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/screenshots/09-results-preview.jpg?raw=true)

</details>

<details><summary>Scope and progress</summary>

Restore the approved interface sequence REV04–32 under the controlled rebuild contract; preserve classification, extraction, review and export behavior. The [visual reference register](README.md) documents 29 recovered rendered turns, reconstructed standalone prototype and 15 browser screenshots. Original standalone source was not recovered. Exact visual parity, production integration and native testing remain open; do not conflate prior functional CI with visual acceptance.

</details>

<details><summary>Next action</summary>

Reconcile every required screen against approved references, complete production integration on the authorized branch, independently verify behavior and exact package, and retain owner approval gates. [Open rebuild PR](https://github.com/Harfoushennium/nmdc-doc-index/pull/69) · [Issues](https://github.com/Harfoushennium/nmdc-doc-index/issues).

</details>

# NMDC Document Index — DESIGN.md

Status: documentation candidate, derived from reconstructed prototype code; NOT an approved visual baseline.

## Authority and evidence
The governing written rebuild contract is [RC-NMDC-UX-001 v1.0](https://github.com/Harfoushennium/nmdc-doc-index/blob/c67233b951e6c5eaeb8563bc8df1c7fe204da875/docs/architecture/RC-NMDC-UX-001-v1.0.md). The current [rebuild dashboard](docs/qa/ui-rebuild-approved/PROJECT-DASHBOARD.md) records evidence and pending acceptance. The [reconstructed prototype CSS](https://github.com/Harfoushennium/nmdc-doc-index/blob/bf949170a4a1793ff618671592bfe0de83661b50/docs/qa/ui-rebuild-approved/mockups/style.css) is source evidence only. Original standalone assets remain unavailable.

## Observed prototype design tokens
- Font: Segoe UI, Inter, system-ui, sans-serif; base 14px.
- Text #182a38; muted #516474; border #d6e0e8; blue #075aa1; nav #152c40; background #f4f7fa; white #fff.
- Heading sizes 27/16/14px; table 13px; table header 12px.
- Sidebar 220px (collapsed 70px); top bar 60px; main maximum 1510px; breakpoints 1050px and 800px.
- Panel radius 7px, padding 14px; button radius 5px, padding 6px 10px; focus outline 2px #0871bc with 2px offset.
- Status tags: good #e3f3eb/#1a6549; warning #fff0d9/#775311; bad #fce8eb/#8b2a39.

These values describe reconstructed light-mode code only. Do not infer missing dark-mode tokens or claim parity with approved historical mockups. Preserve approved workflow, extraction determinism, read-only source DATA, review/approval and Excel export semantics.

## Acceptance
Verify actual renders against recovered reference evidence, including dark mode, classification, source selection and review states. Obtain independent QA and preserve existing release gates; no CLI lint, native acceptance, or visual equivalence is claimed by this document.

Governance: [PSH-PI-035](https://github.com/Harfoushennium/private-skills-hub/commit/71c4e1c38be9600db956ccfc27ef525b7ac97ef7).

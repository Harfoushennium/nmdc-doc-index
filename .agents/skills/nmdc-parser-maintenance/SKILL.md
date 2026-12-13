---
name: nmdc-parser-maintenance
description: Agent-agnostic maintenance workflow for onboarding new NMDC workbook layouts, resolving PARSER_FIX_REPORTS / SUPPORT_REPORTS, adding safe regression fixtures, and verifying updates without mutating DATA or approved snapshots.
---

# NMDC Parser & Application Maintenance Skill

## 1. Non-Negotiable Boundaries
- **DATA is strictly read-only:** Never edit, unmerge, repair, or resave source workbooks in `DATA/`.
- **Approved snapshots are immutable:** Never modify `state/approved/` directly; fixes must go through a normal rescan, review, and explicit owner approval.
- **Privacy & secrets:** Never commit passwords, tokens, or raw client workbook rows into support reports or tests.

## 2. Escalation Ladder (Prefer Lowest-Risk Layer First)
When resolving a `PARSER_FIX_REPORTS/0001` or `SUPPORT_REPORTS/0001` issue, apply the smallest possible layer:
1. **Configuration (`config/classification_rules.csv`, `config/project_identity_overrides.csv`):** For new discipline/category/subcategory terms or project identity aliases.
2. **Structure-Based Parser Profile (`config/parser_profiles.json` via `nmdc_profiler/parser_profiles.py`):** For new workbook column header variants or sheet naming patterns.
3. **Isolated Layout Adapter (`nmdc_profiler/layout_compat.py`):** Only when merged-cell or multi-row header geometry cannot be expressed via profile aliases.
4. **Core Engine (`nmdc_profiler/extractor.py` / `v2/`):** Last resort when a shared extraction or coverage invariant requires a core fix.

## 3. Mandatory Verification & Retry Flow
1. Create a minimal synthetic `.xlsx` regression fixture reproducing the reported layout or edge case (never copy proprietary client rows into git).
2. Write a failing unit test covering the exact worksheet/row/merge expectation.
3. Apply the minimal fix following the escalation ladder above.
4. Run the full V2 and inherited `tests/` suites plus `git diff --exit-code -- DATA`.
5. Package the verified update with `package-manifest.json` (SHA-256 + byte lengths for every payload file) and verify via `v2/ai_support.verify_update_package()`.
6. Before closing any `SUPPORT_REPORTS` entry as `verified_closed`, confirm that **Retry After Fix** actually ran a full rescan and cleared the extraction/coverage flag.

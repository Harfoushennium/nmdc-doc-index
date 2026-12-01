# NMDC Document Index — Aurora / Studio Review 02

Status: OWNER REVIEW PROPOSAL, NOT APPROVED. Role: ChatGPT, mockup designer/implementer and browser self-check. This isolated branch contains no production changes and is not a merge request. Parent is the previously pinned PR #69 candidate; the actual locally supplied full Studio Review 01 HTML is the visual/runtime input, not a claim of exact equivalence to that remote parent.

Owner request: remove earlier UI/UX aesthetic restrictions, enhance visual direction, colors and usability. The previous look is not a design constraint for this candidate. Retain working capabilities and data-safety rules, and provide a complete interactive prototype. All new visual design decisions are proposed, pending owner review. Preserve previous revisions and design evidence. Do not infer approval of changed visual design or proceed to production implementation.

## Launch
Download NMDC_Interactive_Mockup_Aurora_Review_02.html and open it in a browser. The file embeds all runtime and design assets and is a complete standalone demo. All source actions are synthetic; sample XLSX generation is real. Seven workspaces, both appearance modes, classification and review/delivery controls are retained. No actual source file, folder or existing workbook is modified.

## Identity and evidence
Exact local HTML SHA-256: a74d6a2ba1345e9cf79230757dbba6d988a360fab07188b49a3134d22bf49864. Git blob: 1a2bb99ed191419d6d1cff839ce33f62b21cf246. Connector reconstruction produced the identical Git blob. Local complete ZIP (with baseline, overlay, screenshots, runnable browser test and sample workbook) SHA-256: 575d1c37ce2c5fe92664b74b26107bd2d21a5fba4c9abb95e0d802f2813a73cb. The ZIP and screenshots are delivered in the ChatGPT conversation, not claimed to be uploaded in this commit. The standalone HTML is preserved on GitHub. 

Design direction: deep-indigo navigation, cobalt/violet Dashboard, blue Files, purple Classification, amber Review, teal Results, stronger semantic state colors, vector icons, layered surfaces, gradient headings, responsive layout, calculated main-group distribution and resolution progress. Full redesign proposal, not a frozen approved baseline.

QA: 8/8 local browser test groups passed against the exact HTML. Chromium set_content used because file:// and localhost navigation were blocked by the environment; clean device/browser launch still pending. No independent reviewer, no native extraction or actual existing workbook update, no full historical mockup feature parity certification. See browser-qa.json. User visual acceptance remains pending.

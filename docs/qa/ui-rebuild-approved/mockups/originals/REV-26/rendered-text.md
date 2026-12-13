# Original rendered text · REV 26

This is an important requirement. The application must not simply report that extraction was successful when some files, worksheets, rows or fields have been missed.

I recommend introducing a self-improving extraction engine , without allowing the application to rewrite its own code.

I checked the existing User Product Requirements and V2 Release Plan .

Both already require numbered parser-fix reports, identification of affected worksheets, retry after correction, source-file protection and independent review.

We should extend the existing functionality rather than introduce a separate application or redesign the engine from scratch.

### 1. Extraction completeness

There are two different types of completeness that the application must assess.

Extraction completeness Did the engine extract all the required information from the source workbooks? Missing files, worksheets, rows, revisions, transactions or source fields. Classification completeness Was the successfully extracted information classified correctly? Missing vessel names, categories, disciplines or other classification values.

A classification correction will not solve a problem where the extraction engine failed to read an entire worksheet.

The extraction engine should therefore perform a coverage assessment before presenting its results for classification and approval.

### 2. Automatic identification of missing data

Detected issue Application response Entire workbook not extracted Report unsupported or unreadable file Worksheet not recognized Identify the exact worksheet Some document rows skipped Report the affected row ranges Unrecognized column headings Report columns that could not be mapped Missing revision information Compare detected revisions against extracted revisions Missing transaction history Report unprocessed transmittal or status information Unrecognized workbook structure Generate a parser-fix request Unexpected reduction during update Compare against the previous approved extraction Worksheet intentionally excluded Record the exclusion and its reason

The engine must inventory the source structure independently of its normal extraction process. Otherwise, the same parser that misses information could incorrectly report that everything was extracted.

Where the source structure is too unfamiliar to determine the expected number of records, the application should report Coverage unknown , rather than claiming 100% success.

### 3. Updated Review page — interactive mockup REV 26

There is no need for another main sidebar page. Add an Extraction Issues view within the existing Review workspace.

Try selecting issues, preparing a report for AI, and simulating the retry after a corrected parser is installed.

NMDC · Extraction diagnostics prototype NMDC Document Index Dashboard Files Classification Review Results History Settings Extraction Issues Review / Extraction coverage 1 Identify 2 Report 3 Fix 4 Retry Issues detected 3 Recovered 0 Unresolved 3 Report missing data Select all Source / Worksheet Issue 2171-2172 Deliverables.xlsx Installation Register Skipped rows 14 candidate document rows 3291 DOCUMENT REGISTER.xlsx Document History Unrecognized worksheet 76 candidate document rows 2745 Engineering Register.xlsx Master Register Unsupported structure Coverage unknown 3 issues selected Selected issue 3291 DOCUMENT REGISTER.xlsx Worksheet: Document History · Entire worksheet Expected extraction Recognize worksheet headers and extract documents, revisions and transactions. Actual result Worksheet not processed. Prepare AI fix report (3) Source DATA and approved index protected Interactive simulation of reporting, repair handoff and retry. No real report files are generated, no coding agent is invoked, and no software is installed.

The user can also report a missing item manually if the engine's automatic coverage assessment did not detect it.

In the real application, the issue table should use the same Shift/Ctrl multi-selection and bulk actions we agreed for the Files page.

### 4. How the engine should be upgraded

The most important architectural improvement is to separate the workbook-specific extraction logic from the main application.

NMDC Application Dashboard · Files · Classification · Review · Results Core extraction engine File discovery, parser selection, validation and consolidation Parser A METHODS registers Parser B TECH registers Parser C Multi-row headers Parser D Revision history tables New parser profile or adapter Supports a newly discovered workbook structure. Common consolidated data structure All parsers produce compatible records for the same application.

The application should automatically identify which parser or configuration is suitable for each workbook or worksheet, based on its actual structure rather than relying only on filenames.

When a new workbook structure is discovered, the AI should follow this order of preference.

Priority Modification Example 1 — Preferred Configuration only Recognize a new column heading 2 Extend existing parser profile Support headers starting at row 8 instead of row 3 3 Add an isolated parser adapter Support an entirely different revision-history layout 4 — Last resort Modify the shared extraction engine Correct a limitation affecting multiple parser types

The Dashboard, classification system, review workflow and Excel export should remain unchanged unless the issue genuinely requires modifying them.

### 5. How AI will be used to fix the application

I recommend using AI as a development and maintenance agent , not as part of the routine extraction process.

Application detects a problem Automatic diagnostics or a user-reported missing item. Application generates a fix package Collect the relevant evidence and expected correction. AI coding agent investigates Codex, Antigravity or another authorized agent examines the report and repository. AI prepares minimum modification Update configuration or the affected parser and add regression tests. Independent verification Test the problematic workbook and ensure existing supported structures still work. Deliver a versioned update Provide the corrected configuration or tested engine package. User selects Retry After Fix Reprocess the source data and verify recovery. Normal review and approval Include recovered information only after review.

The AI agent should be able to work from the report without requiring the user to explain technical details or understand the source code.

Routine extraction remains deterministic, local and independent of AI subscriptions or API availability.

### 6. Automatic AI fix package

The application should automatically generate a self-contained report.

PARSER_FIX_REPORTS 0040 0041 0042 Latest request READ_ME_FIRST.md Plain-English problem description FIX_REQUEST.json Structured instructions for AI EXTRACTION_ISSUES.xlsx Complete issue register SOURCE_STRUCTURE.json Worksheet and header information PROCESSING_LOG.txt Relevant engine diagnostics TEST_SAMPLES Approved, preferably sanitized examples ACCEPTANCE_CRITERIA.md Required results and regression checks

This follows your existing requirement for separate, sequentially numbered parser-report folders. The report location should be configurable and outside both the source DATA and project root directories.

Confidential source information should not be transmitted to an external AI service automatically. The user must control which diagnostic samples are shared.

### 7. How the AI instructions are standardized

Rather than writing a new prompt every time an extraction issue occurs, I suggest creating a reusable NMDC Parser Improvement Skill in the repository.

Every generated report would refer to this skill.

Instruction Mandatory behaviour Investigate Identify the actual reason information was missed Minimum modification Reuse existing functions and configurations wherever possible Preserve source Never modify original source workbooks Preserve application Avoid unrelated UI or feature changes Preserve data Do not lose revisions, transactions or source links Test the failure Reproduce the reported issue before correcting it Regression test Verify existing supported workbook structures Verify extraction Reconcile expected and actual extracted information Document Record changed files, rationale and test evidence Deliver Provide a versioned, reversible update Approval Do not merge changes or approve recovered data without authorization

This would establish consistent behaviour across different coding agents. You would not need to instruct each agent separately on how to investigate parser issues.

### 8. Verify that the upgrade does not break existing files

Each parser correction should automatically become a permanent regression test.

Parser upgrade verification Illustrative report Existing workbook corpus 56 New structural format 1 Verification Required result Previously supported workbooks No unexpected differences Previously extracted documents No unintended loss Revision and transaction history Preserved New workbook structure Successfully extracted Source file integrity Unchanged Classification compatibility Preserved Approved index Unchanged until approval Rollback Verified These are proposed acceptance criteria, not actual completed test results.

Over time, the engine will support more workbook structures, and the regression-test library will grow with every discovered issue.

### 9. Minimum changes to the existing application

Component Required improvement Dashboard Add extraction coverage and issue indicators Files Show extraction status for each workbook Classification No major change Review Extend existing flags with extraction issues and manual reporting Results Prevent silent inclusion of incomplete, blocked contributions History Record parser versions, repair requests and retry results Settings Configure report location and manage tested updates Extraction engine Extend coverage diagnostics and reusable parser profiles

No additional main sidebar page is required.

### 10. Recommended development strategy

Phase 1 — Improve reporting Reuse the existing parser-report functionality and improve extraction coverage detection. Phase 2 — Extend parser flexibility Make new workbook structures configurable wherever possible, without modifying the shared engine. Phase 3 — Standardize AI maintenance Create the reusable skill, report format, regression-test workflow and controlled update mechanism. Phase 4 — Simplify future repairs The user reports the issue, provides the package to the coding agent, installs the tested correction and selects Retry After Fix.

The long-term objective is an application that becomes more capable with every new workbook structure encountered, without becoming more complicated for the user.

I recommend incorporating this into the existing Review design before moving to the final Excel structure.

The existing requirements support the reporting and retry workflow. The independent coverage assessment, extensible parser architecture and AI maintenance skill are proposed enhancements. I have verified the requirements documents, but not audited the current parser implementation in this turn, so the exact minimum code changes remain to be established. No repository changes have been made.

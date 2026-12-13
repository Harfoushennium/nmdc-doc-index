# Original rendered text · REV 32

Agreed. Settings should include a dedicated AI Support & Maintenance section.

It should not be limited to parser improvements. The user should be able to report any application problem, request a correction, propose an improvement and install a verified fix without needing programming knowledge.

### Settings — REV 32

### 1. Revised Settings organization

General Appearance and application preferences. File locations Output files, reports and backups. AI Support & Maintenance Report problems, diagnose bugs and manage AI-assisted fixes. New Engine and updates Installed versions, parser profiles and software updates. Backup and recovery Recovery points, backup retention and restoration. Advanced Performance and technical maintenance.

### 2. Interactive mockup — AI Support Centre

Try reporting a bug, selecting the supporting evidence, generating AI instructions and simulating the installation of a corrected application.

NMDC · AI Support Centre NMDC Document Index REV 32 Dashboard Files Classification Review Results History Settings AI Support & Maintenance Settings / Support Report a problem Check application health Apply a tested update Track reported issues 1 Describe 2 Evidence 3 AI report 4 Handoff What is the problem? Report type Application bug Where did it occur? Results Describe the problem Excel generation stops before completing. What should have happened? Generate the complete Excel workbook without losing records. Collect supporting evidence Source DATA protected · Controlled AI-assisted maintenance Interactive simulation. No diagnostic files are collected, AI agents contacted or application updates installed.

### 3. Report problems directly from any page

The user should not always need to navigate to Settings to report a problem.

I recommend a small support menu permanently available in the application header.

NMDC Document Index Report a problem Suggest an improvement Capture current screen Run diagnostics Open AI Support Centre

When reporting from a particular page, the application should automatically identify the current workspace, operation, selected file, application version and relevant error messages.

The user only needs to describe what went wrong.

### 4. Types of problems supported

Problem Evidence collected Application crash Exception details and crash logs Button not working Current page, action and relevant diagnostics Missing extracted data Workbook, worksheet, rows and parser diagnostics Incorrect classification Relevant rules, source values and detected results Excel corruption Workbook structure and export validation results Slow performance Processing durations and resource usage UI/UX problem Screenshot and current interface state New requirement Description and expected functionality

### 5. How AI integration should work

1 User reports problem Describe the issue in simple language. 2 Application collects evidence Prepare diagnostics and reproduce the relevant context. 3 AI coding agent investigates Read the repository and identify the root cause. 4 AI prepares a correction Make minimum modifications on a separate branch. 5 Independent QA Verify the fix and existing functionality. 6 Controlled installation Install a compatible, verified update. 7 Retry and verify Repeat the original operation and close the issue only after verification.

The application should support different coding agents rather than depend permanently on one AI provider.

Initially, this can be achieved through automatically generated report packages. Later, supported agent integrations can reduce the manual handoff steps.

### 6. Reusable AI Maintenance Skill

Instead of creating a skill exclusively for parser improvements, we should create a broader maintenance skill containing specialized workflows.

NMDC AI Maintenance Skill Bug investigation and correction Parser and extraction improvements Classification troubleshooting Excel generation and compatibility Performance investigation UI/UX improvements Independent QA and regression testing Update packaging and rollback

Every coding agent working on the repository should follow the same maintenance instructions and minimum-modification policy.

### 7. Compact support register

All issues should remain traceable in a compact table, consistent with the REV 31 History design.

Reference Type Affected area Status SUP-0044 Bug Results Open SUP-0043 Bug Files Under investigation SUP-0042 Extraction Engine Verified SUP-0041 Excel Export Closed

Selecting a report reveals its diagnostics, AI findings, GitHub issue or PR reference, changes, test results and installation history.

### 8. Minimum-modification policy

The application should support AI-assisted maintenance without allowing uncontrolled self-modification.

Configuration corrections before source-code changes. Isolated component fixes before shared-engine changes. No unnecessary redesign or rewriting. No automatic modification of original source data. No automatic merging or installation of unverified AI-generated code. Permanent regression tests for every corrected bug.

The long-term objective is to make the application easy to maintain and improve using AI, even for a non-programmer.

REV 32 extends the previous parser-repair concept to general application maintenance. Direct AI agent communication, automatic screenshot collection, diagnostic packaging and verified update installation are proposed capabilities requiring implementation and testing. No production changes have been made.

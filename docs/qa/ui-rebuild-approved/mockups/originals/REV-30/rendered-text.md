# Original rendered text · REV 30

### History, Settings and Recovery — REV 30

This is the final major UI/UX design topic before consolidating all agreed requirements.

History and Settings should not complicate the normal workflow. The user should only need to visit these pages to investigate a previous operation, change preferences, install a parser correction or recover previous data.

### 1. Navigation

NMDC Index Dashboard Files Classification Review Results History Settings History Previous operations and recovery Index updates Review previous searches and updates. Excel exports Locate previously generated workbooks. Parser improvements Track extraction issues and corrections. Backup and recovery Restore a previous working version.

No additional main sidebar items are necessary. All administrative and recovery functions remain grouped within History and Settings.

### 2. Full interactive mockup

Try switching between History and Settings, selecting an earlier index version, inspecting a parser correction or testing the recovery process.

NMDC · Administrative workspace NMDC Document Index REV 30 Dashboard Files Classification Review Results History Settings Settings Current approved index REV 007 7,810 documents Installed parser 2.0.1 Demo environment General General preferences Appearance Dark Remember previous workspace Reuse source folders, classifications and Excel layout. Protect original source files Always enabled. Cannot be disabled. Save preferences Source DATA protected · Interactive simulation

### 3. History should be an audit trail, not just a log file

The user should see a meaningful summary of each operation instead of raw technical messages.

Operation Information retained New search Selected sources, extraction results and approved records Index update Added, modified, deferred and removed data Classification changes Previous rules, modified rules and affected records Excel generation Output location, version, record counts and delivery status Parser improvement Report reference, correction, engine version and retry results Recovery Selected backup, restored version and verification evidence

The user can expand any operation to view its detailed information. Technical logs remain available when needed but are not displayed by default.

### 4. Recovery should offer different levels

There is no need to restore the entire application just because a classification rule was incorrectly modified.

Undo last change Reverse a recent draft decision. Restore classification settings Recover previous rules or search lists and restage affected results. Recover an Excel export Restore a previous delivered workbook without changing the approved index. Restore approved index Recover a previous consistent document, revision and transaction snapshot. Roll back engine update Return to a previously verified compatible parser version. Reset workspace Archive the current workspace and start again without touching original sources.

Restoring an older approved index should create a new recovery version rather than erase the subsequent history.

### 5. Settings organization

Settings group Available options General Appearance and remembered preferences File locations Excel output, parser reports and backups Backup and recovery Retention, backup creation and recovery Engine and updates Parser version, installed profiles and tested corrections Advanced Performance, diagnostics, cache maintenance and controlled reset

Classification rules, search lists, source folder selection and Excel column configuration remain within their respective workspaces. They should not be duplicated in Settings.

### 6. Complete application workflow

We have now discussed the complete application from initial source selection through final delivery and maintenance.

1. Dashboard New Search or Update Existing Index. Select source folders and view project distribution. 2. Files Discover, select, exclude and inspect source workbooks. 3. Classification Automatically classify data, create new fields and resolve missing values. 4. Review Review proposed changes, extraction completeness and exceptions. 5. Results Configure, preview, generate and update Excel with revision history. History Audit, comparisons and recovery Settings Preferences and maintenance

### 7. Overall design status

UI/UX design coverage 9/9 All planned design topics have been presented. This is design progress, not implementation progress. Dashboard and source selection Discussed File selection and exclusion Agreed direction Dynamic classification Discussed Search lists and conditional rules Agreed direction Classification completeness Discussed Review, extraction issues and AI repair Discussed Excel structure and revision history Agreed direction Excel generation and updating Agreed direction History, settings and recovery Presented Consolidated revision contract Next activity Production implementation and independent QA

### 8. Next step — consolidate the design

We should now prepare a single controlled revision contract containing:

All agreed UI/UX requirements and design principles. A complete interconnected interactive mockup of the application. Comparison against the original Excel project requirements and current V2 application. Existing functionality to retain, functionality to modify and genuinely new requirements. Minimum-modification implementation plan. AI-assisted parser improvement skill requirements. Acceptance tests and regression verification criteria. Traceability between your decisions, mockup revisions and GitHub issues.

This will prevent Codex, Antigravity or another coding agent from interpreting individual mockups differently or unnecessarily rebuilding functionality that already works.

No implementation should begin until the consolidated design is reviewed against the existing application.

REV 30 uses simulated records, backups, recovery validation and engine installation. Actual recovery mechanisms, package compatibility checks and retention rules require repository inspection and testing. The proposed settings defaults are not yet formally approved, and no production or GitHub changes have been made.

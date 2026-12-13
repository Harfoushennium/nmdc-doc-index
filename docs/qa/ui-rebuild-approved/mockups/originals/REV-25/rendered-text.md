# Original rendered text · REV 25

### Review and Approval — REV 25

The Review page should be the final quality-control stage before generating Excel.

The user has already selected the source files, configured classifications and reviewed missing values. There should be no need to repeat those activities.

The application should automatically consolidate all proposed changes and guide the user through the items that require attention.

### 1. What needs to be reviewed?

New documents Documents identified for the first time. Modified documents Changes to previously indexed information. Classification changes Values changed by new rules, search lists or manual corrections. Proposed removals Previously indexed information explicitly selected for removal. Exceptions Extraction errors, classification conflicts and missing required information.

Unchanged documents, previously accepted blanks and already reviewed file exclusions should not require further individual decisions.

### 2. Interactive mockup

The interface follows the agreed design principles: compact tables, Shift/Ctrl selection, bulk actions, progressive disclosure, faded unavailable controls and a clear next step.

Try selecting Modified files , inspecting the before-and-after differences, accepting multiple changes together and deferring a file with unresolved exceptions.

Code execution is disabled for this workspace.

All figures are illustrative. This demo operates at source-file contribution level and does not modify or export real data.

### 3. Before-and-after review

The detailed comparison should only appear when the user selects a file or change.

For example, when updating an existing document:

2642-PRO-001 Approach and setup procedure Modified Field Existing Proposed Revision 01 02 Vessel Name (Blank) SEP-650 Category Reports Procedures Status Under Review Approved Show changed fields only by default. Unchanged information remains available on request.

The user should also be able to expand a source workbook to inspect changes to its documents, revisions and transaction history. The default view remains compact.

### 4. Review exceptions without duplicating work

Exceptions should be grouped by their cause, with a direct action to resolve them.

Exception Recommended action Missing required classification Return to affected classification Conflicting classification rules Open the relevant rules Unrecognized worksheet format View extraction issue and parser report Duplicate versions requiring a decision Inspect file comparison Source file unavailable Retain existing approved data Proposed removal Explicitly confirm removal

When the user returns to Classification to resolve an issue, the application should automatically open the relevant field and affected documents.

After correction, only affected results need to be recalculated and restaged. The user should not need to restart the entire operation.

### 5. Review decisions

Accept Apply the proposed file contribution and its eligible changes. Defer Skip the proposed changes for now. Retain previously approved data. Confirm removal Explicitly remove the previously indexed contribution from the final consolidated data. Reopen decision Change a previous draft decision before final approval.

Bulk acceptance is available for eligible changes, but never includes blocking exceptions or proposed removals automatically.

### 6. Final impact preview

Before final approval, the application should show the actual impact on the consolidated index.

Index comparison Illustrative update: accepted eligible files, confirmed removal and deferred blocking file. METHODS Existing 170 Updated 208 +38 documents TECH Existing 180 Updated 140 -40 documents New documents / net additions +38 Removed documents −40 Deferred source files 1 Existing approved data from the deferred file is preserved.

### 7. Progressive disclosure

Current stage Available primary action Changes awaiting review Accept, defer or resolve All file decisions resolved Save review choices Choices saved Inspect final impact and approve Results approved Continue to Results Excel generated Open Excel

Upcoming actions remain faded until their requirements are satisfied.

### 8. Overall design progress

Dashboard and sources Design discussed Files and bulk selection Design discussed Classification and dynamic fields Design discussed Search lists and rules Design discussed Classification completeness Design discussed Review and approval Under discussion Final Excel structure Pending Export and updating Pending History and settings Pending

My recommendation is to make Review an exception-driven approval workspace, not another document management page.

I have retained source-file-level approval, explicit removal confirmation and the save-before-approval requirement. Classification configuration changes that affect multiple source files will require consistent restaging and impact review; that cross-file behaviour is not implemented in this mockup.

The detailed document comparisons and return-to-classification navigation are demonstrations. No production or repository changes have been made.

The next topic after we agree on this page is the Final Excel structure and output-column selection .

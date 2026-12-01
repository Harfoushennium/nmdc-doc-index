# Original rendered text · REV 15

The missing step is individual file selection before extraction .

Selecting source folders should not automatically mean that every Excel file in those folders will be included in the final consolidated index.

The Classification page also needs to serve a real purpose: allowing the user to visually understand, inspect and correct the grouping of extracted documents, without dealing with mapping rules or technical configurations.

### 1. Redesigned application workflow

1 . Dashboard Select operation and source folders 2 . Files Discover, select and exclude individual Excel files 3 . Classification Inspect and correct document grouping 4 . Review Review changes, exclusions and exceptions 5 . Results Generate or update the final Excel workbook

The new Files page is different from the previously removed Sources page. Folder configuration remains on the Dashboard. Files is where the user controls exactly which discovered workbooks contribute to the final result.

### 2. Full interactive mockup — REV 15

Test the workflow from beginning to end. Try excluding a workbook, removing previously indexed data, changing a document classification and generating the consolidated Excel result.

Interactive desktop prototype — REV 15 NMDC Document Index Dashboard Files Classification Review Results History Settings Classification Setup Files 3 Classify 4 Review 5 Excel Inspect document classification Document grouping 6 file contributions All projects 12 unclassified documents Assign a group before approval. METHODS 213 Procedures 128 docs 2642 - Method Deliverables.xlsx 128 documents Drawings 55 docs 2171 - Deliverables.xlsx 55 documents Sketches 30 docs 2172 - New Deliverables.xlsx 30 documents TECH 120 Unclassified 12 Classification details 2642 - Method Deliverables.xlsx Main group METHODS Category Procedures Demo: reclassify the displayed batch of documents. Continue to Review Expand Unclassified and select the affected file to resolve its grouping. Original files protected NMDC V2 Design simulation with a small illustrative dataset. No real files are read, extracted, modified or deleted.

### 3. Individual file selection

The Files page should be similar to a document manager, with a compact table rather than individual large cards.

Discovered files Example Discovered 56 Selected 49 Excluded 7 Workbook Group Status 2642 Deliverables.xlsx METHODS New 3291 Register.xlsx TECH Modified 2171 Register.xlsx METHODS Duplicate 2172 Register.xlsx METHODS Unchanged Old Register.xlsx TECH Excluded

The production table should include the filename, project number where identified, source folder, last modified date, main group and file status.

It should also support bulk inclusion and exclusion, sorting, filtering, opening the original file and opening its folder.

Duplicate versions should be identified automatically, with the latest eligible version proposed for extraction according to the existing duplicate-handling requirements.

### Exclusion versus removal

These are two different operations and should not be confused.

Action Effect on final Excel Uncheck a new file Do not include its data Uncheck an existing file during an update Retain its previously approved data; skip processing Remove previous data from index Propose deletion of that file's contribution from the consolidated index Open original file Inspect the source workbook

No action deletes the original source workbook from the computer.

### 4. Classification page — overall redesign

The Classification page should be a visual workspace for organizing the extracted engineering information .

It should not display technical mapping rules, formulas, keyword-matching configuration or database fields.

### Proposed desktop layout

Proposed desktop arrangement with the classification tree on the left and selected documents on the right.

The user selects a group, and the corresponding documents appear immediately in the adjacent table.

### Interactive visual classification concept

METHODS 3 TECH 2 Unclassified 1 Group hierarchy METHODS All documents Procedures 2 Sketches 1 METHODS 3 docs 2642-PRO-001 Pipeline installation procedure Installation / Procedures 2642-SKT-002 Pipeline installation sketch Installation / Sketches 2171-PRO-010 Topside lifting procedure Installation / Procedures Move selected (0) Try selecting an unclassified document and moving it into TECH or METHODS. The group counts update automatically in this independent demonstration.

The actual classification hierarchy should support:

Main group Discipline Category Subcategory Individual documents

All levels should be dynamic and based on the classification structure defined for the project.

### 5. What each page is responsible for

Page Main function Primary action Dashboard Choose operation, folders and view statistics Discover Files Files Control which source workbooks contribute data Extract Selected Files Classification Organize and correct extracted documents Continue to Review Review Accept or defer changes and removals Approve Results Results Deliver the consolidated workbook Generate Excel History Inspect previous operations View details Settings Manage advanced preferences Save settings

The separation is important. The user selects files on the Files page, organizes documents on the Classification page, and approves changes on the Review page.

### 6. Additional UI/UX improvements

Drag-and-drop classification Move selected documents between groups without editing mapping tables. File discovery before extraction Give the user control over the source-file list before undertaking the full extraction. Remember classification corrections Offer the option to reuse classification corrections in future searches without exposing the underlying mapping rules. Undo and restore Allow excluded files and proposed classification changes to be restored before approval. Clean Excel output Include only the required engineering document information. Keep internal processing data and mapping rules outside the standard output.

I recommend adopting this overall workflow rather than continuing to improve individual controls without considering the complete user journey.

The additional Files page, pre-extraction selection stage and visual classification editor are new design proposals. The mockups use illustrative data; the actual folder picker, dynamic hierarchy, record-level classification, safe removal handling and export behaviour still require implementation and verification. No repository changes have been made.

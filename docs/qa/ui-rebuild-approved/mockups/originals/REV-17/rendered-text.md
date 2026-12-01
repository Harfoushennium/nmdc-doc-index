# Original rendered text · REV 17

### Classification workspace — REV 17

Now that we have agreed on the Files page, the Classification page should follow the same professional desktop design.

Its purpose is to let the user understand how documents have been classified, identify incorrect classifications and reorganize documents visually , without having to edit mapping rules.

I suggest combining the navigation hierarchy of Windows Explorer, the data-grid interaction of Excel and the visual grouping capabilities of Power Query.

### 1. Interactive mockup

Try expanding the classification tree, selecting multiple documents using Shift or Ctrl, moving documents between categories and resolving unclassified documents.

Code execution is disabled for this workspace.

You can test bulk classification by selecting the three unclassified documents, then moving each to its appropriate group. The counts and classification tree update automatically.

### 2. Classification hierarchy

The classification tree should reflect the actual engineering document hierarchy.

METHODS Main group Installation Discipline Procedures Category Pipeline Subcategory 2642-PRO-001 2642-PRO-002 Topside Bridge Sketches Drawings Marine TECH Unclassified

Every group, discipline, category and subcategory should be dynamic. The hierarchy should not be hard-coded into the application.

### 3. Visual classification statistics

In addition to the tree and document table, I suggest providing an optional Distribution view. This helps the user identify the distribution of documents and spot unusual classifications.

Document distribution Example METHODS TECH METHODS 3,760 Documents Procedures 1,820 48.4% Drawings 940 25.0% Sketches 650 17.3% Reports 350 9.3% Select any category to inspect its contribution. In the application, selecting a bar would display its documents in the classification table.

This should be an optional view within Classification, not another sidebar page.

### 4. Classification management

The user should be able to manage the classification structure visually, in the same way that folders are managed.

Create group Add a new discipline, category or subcategory. Rename group Correct or standardize classification names. Merge groups Combine duplicate or similar classifications. Move documents Move individual or multiple documents. Remove group Remove an empty classification group without deleting documents. Undo Restore previous classifications.

These additional actions could be available by right-clicking a classification group, rather than overcrowding the toolbar.

### 5. Intelligent classification corrections

There is one important design decision: what happens when the user corrects a classification?

For example, the application has incorrectly classified a Rigging Sketch under Drawings. The user moves it into Sketches.

The application could offer the following options.

Apply classification correction Example: Moving a Rigging Sketch Current classification METHODS / Installation / Drawings New classification METHODS / Installation / Sketches / Rigging Selected documents only Correct the currently selected documents. Apply to similar documents in this search Preview matching documents before applying. Remember for future searches Preview and save a reusable classification instruction. Confirm preferred behaviour

This would allow the application to improve its automatic classification over time without exposing the technical mapping rules to the user.

### 6. Recommended Classification page structure

Component Purpose Dashboard counters Main-group counts, unclassified and corrected documents Project dropdown View all projects or one specific project Classification tree Navigate the complete hierarchy Document table Inspect documents within the selected group Bulk actions Move multiple documents together Distribution view Visualize classification statistics Corrections register Track manual classification changes Continue to Review Proceed to the next workflow stage

### 7. Overall design progress

UI/UX design review 2 / 7 Dashboard and source selection Agreed direction Files and multi-selection Accepted Classification Under discussion Review and exceptions Pending Results and Excel structure Pending History Pending Settings Pending

My proposed default is to make Classification primarily a visual inspection and correction workspace. Correctly classified documents should not require individual review.

The mockup supports multi-selection, moving documents, drag-and-drop onto expanded subcategories, project scoping and undo. Group creation, renaming, merging and reusable classification instructions are additional proposals for discussion, not implemented features. Original source-family information must remain preserved for traceability.

No repository changes have been made.

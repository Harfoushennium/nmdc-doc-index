# Original rendered text · REV 20

The application needs a dedicated Classification Completeness Review . The user should not have to wait until the final Excel file is generated and then manually search for blank cells.

More importantly, the application must distinguish between a classification that failed to detect a value and a classification that is genuinely not applicable to a particular document.

### 1. Classification completeness dashboard

After extraction and classification, the application automatically checks every classification column.

Classification completeness Illustrative: 7,662 documents Classification Populated To review Valid blanks Completion Main Group 7,662 0 0 100.0% Discipline 7,500 162 0 97.9% Category 7,460 202 0 97.4% Subcategory 7,100 312 250 95.9% Vessel Name 2,500 362 4,800 95.3% Installation Phase 6,100 420 1,142 94.5% Populated Valid blank Requires review

In the production application, clicking any number in the To review column opens the corresponding documents in the review table.

Completion measures how many classification decisions have been resolved, not simply how many cells contain text. A legitimate blank should not reduce the completion percentage.

### 2. Define when a classification requires a value

When creating a new classification, the user defines its completeness requirement.

Required Every applicable document must have a value. Example: Main Group, Discipline, Category. Conditionally required A value is required when specific conditions are satisfied. Example: Vessel Name is required for documents belonging to a user-defined vessel-specific category. Optional A blank value is acceptable. The user can still inspect unmatched documents to identify missing search-list entries or improve detection rules.

The application must not assume that a vessel name exists in every marine procedure. Applicability conditions must be defined by the user, and a missing source value must never be replaced by an invented classification.

### 3. Interactive mockup — Classification Review REV 20

This is how I propose integrating the completeness review within the Classification page.

Try the following:

Select Vessel Name and display unmatched documents. Select several rows using Shift or Ctrl. Add a missing vessel name or alternative spelling to the search list. Assign a value manually, or mark selected non-required blanks as valid. Watch the completion statistics update automatically.

Code execution is disabled for this workspace.

The mockup uses a compact table with the same selection behaviour as the Files page. The user can resolve multiple documents together instead of reviewing every blank cell individually.

For example, adding SEP-750 and its alternative names resolves both sample documents containing that vessel name. The user does not need to assign each cell separately.

### 4. Intelligent review of missing values

Rather than displaying hundreds of blank cells individually, the application should group similar issues and suggest how to resolve them.

Suggested classification improvements Example SEP 750 / SEP-750 Possible missing vessel name 42 Documents DLB 1000 Possible missing alternative spelling 18 Documents Pre-commissioning Possible missing classification category 26 Documents Structural design documents Possibly not applicable to Vessel Name 186 Documents Insufficient source information Manual investigation required 12 Documents Candidate suggestions are not automatically accepted as classification values.

This allows the user to resolve an entire group of missing classifications by making one correction to the search list or classification rules.

### 5. Available actions when reviewing blank cells

Action Effect Add search-list entry Detect a previously unrecognized name Add alternative name Recognize another spelling of an existing name Modify rule Improve the existing classification logic Assign value Populate selected documents manually using verified information Not applicable Record that the classification does not apply Accept blank Leave optional information blank with a recorded decision Modify requirement Change when the classification requires a value Undo Restore previous classification decisions

All rule changes should be previewed against the entire relevant dataset, including previously populated values. Fixing missing values must not introduce incorrect classifications elsewhere.

### 6. How valid blanks appear in the final Excel

The user should be able to configure the output representation for legitimate blank values.

Blank value representation Leave Excel cell empty Write N/A for non-applicable classifications Write a dash for accepted blanks Document Title Vessel Name Jack-up barge setup procedure SEP-650 Topside installation procedure DLB-1000 Structural design calculation Pipeline stress analysis Both blank examples have been reviewed and confirmed as not applicable.

I recommend leaving the cell genuinely empty by default. This keeps the final Excel file clean and suitable for pivot tables.

The reason for accepting a blank is retained internally rather than creating unnecessary columns in the final Excel file.

### 7. Remember previous decisions

This is essential when the user updates an existing index.

Situation Application behaviour Previously accepted blank, source unchanged Remember the decision Source document title modified Re-evaluate the classification New vessel added to search list Recheck applicable documents Existing rule modified Preview affected classifications Previously accepted blank now has a match Propose the detected value for review Manual classification entered previously Preserve it unless the user changes it or a source change requires review New document discovered Apply current classification rules

The user should not have to repeatedly review the same legitimate blank cells during every update.

### 8. Revised classification workflow

Automatic classification Apply the existing rules and search lists. Completeness assessment Identify missing, conflicting and valid classification values. Group similar missing values Identify common keywords, missing names and possible rule improvements. Resolve in bulk Update search lists, modify rules, assign values or accept legitimate blanks. Recalculate and preview Recheck the relevant documents and display the impact of corrections. Review and approve Resolve or defer blocking exceptions under the existing review controls. Generate Excel Deliver the approved classification columns using the selected blank-value representation.

### 9. Final proposed Classification tabs

Explore Visual hierarchy, document grouping and distribution Customize Dynamic fields, classification rules and search lists Completeness Review and resolve missing classifications Excel Preview Inspect the resulting classification columns

The objective should be 100% resolved classifications, not necessarily 100% populated cells.

A blank cell that has been reviewed and determined to be valid is a successful classification decision. An unexplained blank in a required field is an unresolved exception.

The mockup demonstrates completeness checking, bulk selection, search-list improvement, rule recalculation, manual assignment and accepted blanks. Automatic grouping of similar issues, configurable applicability conditions and persistent decision history remain proposed features. No implementation changes have been made.

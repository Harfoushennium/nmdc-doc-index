# Original rendered text · REV 09

Yes. There is no need for a separate Sources page because source selection and management are already included in the Dashboard.

I will also improve the Project Explorer. Instead of displaying a total document count for each project, it will display separate columns for each main classification group, such as METHODS and TECH. These columns will be generated dynamically from the actual classification structure, not hard-coded.

### Dashboard — Concept 09

### Interactive revised mockup

Try selecting and deselecting source folders, adding another folder, switching between New Search and Update Existing Index, and opening the Project Explorer.

Interactive desktop prototype — REV 09 NMDC Document Index Dashboard Classification Review Results History Settings Dashboard New Search Create a new index Update Existing Index Continue previous work EXISTING CONSOLIDATED INDEX NMDC_DOCUMENT_INDEX.xlsx Last approved: 29 Nov 2026 Change Source data 2 of 2 selected Add folder Select all Deselect all Folder path — simulated picker Example source family METHODS Cancel Add folder Source folder Group DATA\METHODS METHODS DATA\TECH TECH Check for Updates Unchecked folders are skipped for this update. Their previously approved data is retained. Existing index Projects 8 View project list Documents 7,662 METHODS 3,760 TECH 3,902 Revisions: 10,978 Transactions: 40,494 Updated index comparison Metric Existing Proposed Change Projects 8 — — Documents 7,662 — — METHODS 3,760 — — TECH 3,902 — — Run an update to activate the comparison. Open existing Excel Original source files protected NMDC V2 Simulated interface. Project names, group counts and update scenarios are illustrative, not extracted project data.

### 2. Source folder selection

The source table replaces the separate Sources page.

Control Function Add folder Add another source location Checkbox Include or exclude a folder for the current search Select all Include all listed folders Deselect all Exclude all listed folders Remove Remove the folder from the selection list Remember sources Restore the previous selection when updating an existing index

Important: Deselecting a folder during an update must not delete its previously consolidated records. It simply skips that folder for the current operation.

### 3. Project Explorer layout

The revised compact list will look like this:

Project Explorer 8 projects Project No. Project Name METHODS TECH 2642 Pipeline installation project 580 1,280 3291 Offshore development project 640 880 2171 Topside installation project 840 400 2172 Bridge installation project 710 270 2722 Subsea development project 410 412 2745 Pipeline and cable project 280 360 2801 Marine construction project 210 150 2910 Engineering support project 90 150 Group totals 3,760 3,902 Illustrative data. There is no combined total column.

The columns should reflect whichever main groups exist in the actual index. If additional main groups are introduced later, the table should automatically accommodate them.

### 4. Simplified sidebar

Dashboard Search, update, source selection and statistics Classification Visual grouping of extracted documents Review Changes and exceptions Results Final consolidated Excel data History Previous searches and updates Settings Advanced configuration and recovery

### 5. Design progress

Left sidebar navigation New Search and Update Existing Index side by side Context-sensitive Dashboard with faded inactive results Existing versus proposed index comparison Project count, number and name Project Explorer with separate main-group counts Source folder table with selection checkboxes Remove separate Sources navigation page

I have added group totals at the bottom of the Project Explorer as an additional proposal, while removing the combined document-count column as requested.

The source selection table also distinguishes temporarily deselecting a folder from removing it from the list. Neither operation should silently delete previously approved records.

No implementation changes have been made.

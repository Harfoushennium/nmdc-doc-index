# Original rendered text · REV 29

### Excel Generation and Updating — REV 29

We'll retain the REV 28 design: latest-revision INDEX, separate Revision History and Transaction History, history navigation and automatic capacity management.

The next step is to design how the application generates and updates these Excel workbooks without losing previous data, formatting, classifications or user-added information .

### 1. Excel delivery options

The application should distinguish between updating the consolidated data and updating the Excel output.

Create new Excel workbook Generate a new consolidated index without modifying previous workbooks. Update existing Excel workbook Update the managed index and history tables while preserving compatible user-added information. Save as a new version Generate an updated copy while keeping the previous Excel workbook available for comparison or recovery.

Updating the internal index should not automatically overwrite an Excel file. Excel generation remains a separate, controlled operation.

### 2. Interactive export and update mockup

Try selecting an existing workbook, choosing which user-added information to preserve, checking the proposed changes and generating the updated output.

NMDC · Excel delivery prototype NMDC Document Index Dashboard Files Classification Review Results History Settings Generate Excel Sample index approved and ready 1 Destination 2 Inspect 3 Confirm 4 Deliver How do you want to save the index? Create new workbook Update existing workbook Save as a new version Existing workbook Browse Simulate a history exceeding Excel capacity Simulate an open or locked workbook Additional checkboxes are demo controls for testing exceptional situations. Inspect workbook Original sources and approved index protected The inspection, file picker and delivery checks are simulated. The demo does not read or write local Excel files.

### 3. What happens to user-added Excel information?

Suppose the user has added their own remarks, action owners and priority columns to the existing Excel index.

The application should preserve them when the document list is updated.

Existing INDEX Document No. Rev. Remarks Priority 2642-PRO-001 01 Check rigging High 2171-DWG-015 00 For site team Normal Update extracted data Updated INDEX Document No. Rev. Remarks Priority 2642-PRO-001 02 Check rigging High 2171-DWG-015 01 For site team Normal 2745-CAL-005 00 Revisions updated. Document-level remarks retained.

User information must be associated with a stable document, revision or transaction identity, not the Excel row number .

If a note relates specifically to Revision 01, it should remain associated with that revision rather than automatically move to Revision 02. The user must be able to review information belonging to removed records before it is archived.

### 4. Existing Excel formatting and tools

Existing workbook content Proposed behaviour User-added columns Preserve by stable identity User remarks Preserve at the appropriate document or revision level Column widths and order Retain Table formatting Retain Conditional formatting Preserve and verify ranges Formulas Preserve and verify references Pivot tables Retain where compatible and validate Additional worksheets Do not modify unnecessarily Dynamic live-filter module Preserve in compatible macro-enabled workbooks Manually changed extracted values Report conflicts for resolution

The application should modify its own managed tables only. It should not rebuild the entire workbook unnecessarily.

New workbooks can be macro-free XLSX files. An existing XLSM workbook containing your dynamic live-filter tool must not be silently converted into XLSX, as this would remove its VBA functionality.

Macro and ActiveX preservation must be tested in actual Microsoft 365 before existing-workbook updates are enabled for such files.

### 5. Safe handling of large datasets

The user should not have to calculate the number of workbooks required.

Automatic export planning Approved consolidated index Complete data, regardless of Excel capacity Capacity assessment Rows, columns, hyperlinks, file size and available resources Fits Excel Single workbook Exceeds capacity Linked project-based archive

When an existing export already consists of several workbooks, the application should identify the affected project partitions and regenerate only those requiring an update, where the export schema permits it.

All parts of the delivered archive must be reconciled to the same approved snapshot. A complete version should be validated before replacing the previous delivery.

### 6. Backup and recovery

Output folder NMDC_Document_Index.xlsx Backups REV001_2026-11-25 REV002_2026-11-27 REV003_2026-11-29

Before replacing an existing workbook, the application creates a verified backup, generates the proposed output in a temporary location, validates the result and publishes it only after all required checks pass.

If generation fails, the previous working Excel file remains available.

### 7. Situations the application must handle

Situation Application behaviour Workbook is open or locked Ask the user to close it or save a new version User column conflicts with a new classification Offer rename or explicit reconciliation Document removed from index Preserve associated user information in an archive Excel capacity exceeded Propose partitioning Workbook damaged Preserve it and offer a new output Unrecognized existing workbook Inspect compatibility before updating Export interrupted Retain the previous valid output Manual modification to extracted data Report the difference; do not silently import it

An arbitrary existing Excel file should not automatically become the authoritative index. If the internal processing history is missing, the application must first validate whether the workbook can be safely adopted as a baseline.

### 8. Overall design progress

UI/UX design roadmap 7 of 9 topics discussed Dashboard and source selection Discussed Files and bulk selection Discussed Dynamic classification Discussed Search lists and classification rules Discussed Classification completeness Discussed Review, extraction issues and AI repair Discussed Excel structure and history navigation Discussed Excel generation and updating Current History, settings and recovery Pending

The principle is to update the data without unnecessarily changing the user's working Excel environment.

Preservation of custom formulas, pivot tables, macros and ActiveX controls is a proposed requirement, not a verified capability. This must be independently tested before implementation is accepted.

No production or repository changes have been made.

The next and final design topic is History, Settings, Backup and Recovery , after which we can consolidate all the agreed mockups and requirements into a single revision contract for implementation.

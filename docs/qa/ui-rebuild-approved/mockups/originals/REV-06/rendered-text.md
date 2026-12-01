# Original rendered text · REV 06

The previous mockup was too focused on an existing index. It did not clearly show how the user starts a new search, selects source data or continues from a previous consolidated file.

The interface should follow the logical execution sequence of the user's work , rather than simply presenting a collection of functions.

### 1. Revised workflow

For a new search, source selection is mandatory. For an existing index, the previously selected sources should be remembered and can be reused or changed.

### 2. Revised left sidebar

The sidebar should follow the same logical sequence.

Home Starting point New Search Start a new consolidation Sources Select and manage data Classification Explore extracted groups Review Review proposed changes Results Generate or update Excel History Settings

### 3. Interactive mockup — Concept 06

Try starting a New Search and selecting the source data. Alternatively, use Update Existing Index and see how the application reuses previous settings.

Interactive desktop prototype NMDC Document Index Home New Search Sources Classification Review Results History Settings Home What would you like to do? New Search Search source workbooks and create a new consolidated index. Update Existing Index Continue from the previously consolidated results. Open another index LAST CONSOLIDATED INDEX NMDC_DOCUMENT_INDEX.xlsx Last updated: 29 Nov 2026 Documents 7,662 Source files 56 Open Excel Original source data protected NMDC All operations are simulations. Source selection, extraction, approval and Excel delivery do not modify actual files.

### 4. Important improvements over the previous design

Function Revised behaviour New Search Prominent action on Home and the sidebar Source selection First operation before starting a new search Existing index Reuse previous results and remembered sources Search Available only after selecting valid source data Classification Display results after extraction Review Display proposed changes and exceptions Results Generate or update the consolidated Excel file Advanced settings Remain outside the primary workflow

By New Search , I am treating your request as starting a new source-data search, extraction and consolidation operation, rather than searching within the extracted records. Your separate Excel Live Filter remains the tool for searching the final consolidated data.

### 5. One additional improvement to discuss

For source data selection, I suggest supporting the following three options.

Select a main folder Automatically discover eligible workbooks in its subfolders. Select multiple folders Combine registers stored in different locations. Select individual Excel files Consolidate only specifically selected registers.

I recommend supporting all three, while remembering the selected sources for future updates.

This is a proposed expansion of the current source-selection interface. Multiple independent folders and individual-file selection need to be reconciled against the existing source-family, duplicate-selection and data-preservation requirements before implementation.

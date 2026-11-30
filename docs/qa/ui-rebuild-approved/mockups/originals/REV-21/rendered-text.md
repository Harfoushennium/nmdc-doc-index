# Original rendered text · REV 21

### NMDC Classification Studio — REV 21

This revision combines the complete classification workflow into one interactive workspace. It is no longer a collection of separate demonstrations.

The user can work with four tabs:

Tab Purpose Explore Visual hierarchy, document distribution and manual corrections Customize Create classifications, search lists, rules and additional Excel columns Completeness Review missing values, conflicts and legitimate blanks Excel Preview Inspect the resulting columns and values before approval

The demo includes seven classification methods, editable sample documents, bulk selection using Shift/Ctrl, configurable completeness requirements and live recalculation.

### Interactive full mockup

Start with Customize → Vessel Name to inspect the vessel search list, or open Completeness to resolve the deliberately missing classifications in the demo.

You can also create a completely new classification and test it against the sample data.

Code execution is disabled for this workspace.

### 2. Recommended demo tests

I have included sample data specifically to test successful detection, missed classifications, alternative spellings, multiple matches and incomplete source information.

Test What to try Expected result Search list Add SEP-750 through suggested missing names Two previously missed vessel classifications are populated Alternative names Add another spelling of DLB-1000 Matching documents use the standardized vessel name Conditional rules Add a Category rule for Pre-commissioning Previously unclassified document receives a category Pattern extraction Inspect Pipeline Diameter Extracts 24 or 48 from document titles Direct extraction Create a classification using Worksheet Name New column receives source worksheet names Derived value Inspect Revision Year Automatically extracts 2026 from revision dates Manual assignment Select multiple documents and assign an Engineering Package Selected documents receive the same classification Combined method Edit Marine Equipment and its additional condition Detection is restricted to matching source groups Legitimate blanks Select structural documents and accept blank vessel names Completeness improves without inventing vessel names Excel columns Add, rename, include or reorder classifications Excel Preview updates automatically Source changes Edit a sample document title Classification is recalculated Undo Reverse a classification change Previous draft is restored

### 3. Available classification methods

Search List Matching Vessel names, equipment names, platforms and contractors. Maintain a list of official names and aliases. Conditional Rules Document types, disciplines and installation activities. Combine matching conditions with AND / OR. Pattern Extraction Pipeline sizes, vessel codes and document-number components. Extract recognizable information from text. Direct Extraction Worksheet name, source filename and existing source fields. Copy the extracted value directly. Derived Value Revision year, month or standardized text. Transform an existing extracted value. Manual Assignment Engineering remarks or special project classifications. Assign a verified value to selected documents. Combined Method Vessel or equipment detection limited to specific groups. Combine search lists with additional conditions.

### 4. Overall classification workflow

The normal user should spend most of their time in Explore and Completeness , rather than repeatedly entering the configuration interface.

1 Automatic classification Existing rules and search lists are applied. 2 Completeness assessment Missing values and conflicts are identified. 3 Bulk review Similar documents are selected together. 4 Improve detection Modify a rule or search list only when necessary. 5 Live recalculation Check both newly populated and previously populated values. 6 Excel Preview Verify the classification columns and accepted blanks. 7 Continue to Review Carry proposed changes and unresolved exceptions into the approval workflow.

### 5. Classification feature coverage

Dynamic classification fields In demo Seven classification methods In demo Editable search lists and aliases In demo Paste search lists from Excel In demo Multiple AND/OR rule conditions In demo Rule priority and conflict detection In demo Required, conditional and optional fields In demo Live before-and-after preview In demo Visual hierarchy and independent grouping In demo Shift/Ctrl multi-selection In demo Drag-and-drop classification In demo Manual values and accepted blanks In demo Completeness review In demo Dynamic Excel columns and ordering In demo Undo classification changes In demo Persistent reusable search-list library Production proposal Native Excel/CSV list import Production proposal Advanced automatic discovery of unknown terms Production proposal Dependencies between classification fields Production proposal Dedicated group rename and merge operations Production proposal

The main design principle is that the user should be able to create almost any engineering classification without requesting a modification to the application code.

This is an integrated interactive prototype using illustrative documents. Its controls and calculations are designed to operate within the demo, but native desktop behaviour has not been independently tested. Pattern extraction currently uses predefined patterns, candidate discovery uses simple vessel-name patterns, and Excel Preview is not the actual lossless revision-and-transaction export.

No production code or GitHub repository changes have been made.

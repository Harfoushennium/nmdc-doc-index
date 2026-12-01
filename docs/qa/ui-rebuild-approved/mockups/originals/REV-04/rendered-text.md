# Original rendered text · REV 04

We will use Concept 03 as the starting point , refining each part individually with interactive mockups before moving to implementation.

### Design discussion roadmap

1 Home page and startup experience Discussing 2 Source folders and file management Pending 3 Incremental update and processing Pending 4 Visual classification and grouping Pending 5 Review of changes and exceptions Pending 6 Final Excel structure and extracted fields Pending 7 Export and updating existing Excel files Pending 8 Settings, history and recovery Pending

### 01 — Home page and startup experience

The Home page should answer four questions immediately:

Which consolidated index am I working with? Which source folders are connected? Is there anything that needs my attention? How do I update or open my Excel index?

I do not think the Home page needs detailed technical statistics, revision charts, processing configuration or a permanent multistep wizard.

### Proposed designs

A — File-centric Focuses on the consolidated Excel file. B — Overview Focuses on statistics and classification. C — Project workspace Focuses on continuing previous work. D — Combined Combines the essential functions of A, B and C.

I recommend Option D , with the consolidated file as the central element and a small overview of its content.

### Interactive mockup — Home page

Test the three startup conditions: an existing index, a first-time setup and an index requiring attention.

Home page — Concept 04 Existing index First launch Needs attention NMDC Document Index Document consolidation utility Your document index Change index NMDC_DOCUMENT_INDEX.xlsx Approved index available Last updated: 29 Nov 2026 Documents 7,662 Revisions 10,978 Transactions 40,494 Update Index Open Excel Connected sources 56 files · METHODS & TECH Manage Document classification Explore document groups and categories Open another index Create new index Original workbooks protected Local application Interactive mockup only. Historical corpus totals and illustrative update scenarios; no actual file operations.

### Important design decisions

I suggest that the application automatically opens the last used workspace. There is no need to select the same source folders and consolidated Excel file every time.

Open Excel should open the existing delivered file immediately, without requiring another scan or export.

Update Index should be the main action. A full rescan should be available when needed, but not compete with the normal incremental update button.

Warnings and exceptions should appear only when relevant.

### Your decision — Home page

Preferred design A — File-centric B — Overview dashboard C — Project workspace D — Combined design (Recommended) Other / My own design Features to retain on the Home page Automatically reopen the last used workspace Show document, revision and transaction counts Show connected source files Show classification overview Direct Open Excel button Show exceptions only when relevant Create new index and open existing index options Keep full rescan under advanced controls Further improvements Submit design feedback

We will remain on the Home page until you are satisfied with its layout and behaviour. The existing approval and data-preservation requirements remain unchanged during this design discussion.

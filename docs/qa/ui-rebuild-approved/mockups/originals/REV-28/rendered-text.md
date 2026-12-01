# Original rendered text · REV 28

You're right. The final Excel workbook should provide both a clean index of the latest revisions and access to the complete document history , similar to the original Excel project.

We should not force the user to choose between the latest document index and the complete historical data. Both should be available by default.

### Excel workbook structure — REV 28

### 1. Proposed worksheets

INDEX One row per document, showing the latest revision, current status, classifications and document link. Main working sheet REVISION HISTORY One row per document revision, including previous revisions, dates, statuses and links to available revision files. Complete revision register TRANSACTION HISTORY Complete issue, return, transmittal, comment and status history for every revision. Detailed document-control history DOCUMENT EXPLORER Select a drawing or procedure and view its complete revision and transaction history in one place. Optional navigation sheet

Each register should contain a properly named native Excel table. The Document Explorer would be a lightweight navigation sheet rather than another duplicate data register.

### 2. Interactive Excel mockup

Click View history beside any document in the INDEX sheet. Select a revision to inspect its associated transactions, or switch between the worksheet tabs at the bottom.

NMDC_Document_Index.xlsx File Home Insert Data Review View Master Document Index Latest revision of every document Documents 3 Revisions 8 Transactions 12 Project Document No. / Title Latest Rev. Status Revisions History 2642 2642-PRO-001 SEP-650 approach and setup procedure 02 Approved 3 View history 2171 2171-DWG-015 Topside installation arrangement 01 For Construction 2 View history 2745 2745-CAL-005 48-inch pipeline stress analysis 02 Approved 3 View history INDEX REVISION HISTORY TRANSACTION HISTORY DOCUMENT EXPLORER Ready 100% · Excel simulation Interactive simulation containing 3 documents, 8 revisions and 12 transactions. No real Excel files or document links are accessed.

### 3. How the tables are interconnected

INDEX 2642-PRO-001 · Latest REV 02 Project + Document Number REVISION HISTORY Revision 00 Revision 01 Revision 02 Document identity + Revision identity TRANSACTION HISTORY Rev. 00 Issued Returned Rev. 01 Issued Returned Rev. 02 Issued Returned

The engine must maintain stable relationships between documents, revisions and transactions, regardless of the order of rows in Excel.

The latest revision must be determined using the applicable revision sequence and source information, not simply the highest alphabetical or numerical revision value.

In Microsoft 365, the Document Explorer could use native Excel formulas and a document selector without requiring another VBA live-filter module. The exact one-click navigation behaviour shown in the mockup would need to be verified in real Excel; a standard hyperlink alone cannot change a document selector.

### 4. What happens when Excel's limits are exceeded?

Excel has limits that the application must check before generating a workbook .

Maximum rows per worksheet 1,048,576 Including the header row Maximum hyperlinks per worksheet 65,530 Important for document and source links

These are Microsoft's documented limits. The hyperlink limit could become a problem considerably earlier than the row limit, particularly when every record has both a document link and a source workbook link. Microsoft Support +1

### 5. Recommended solution — scalable Excel delivery

I would not simply split a large table at row 1,048,576. That could separate revisions of the same document across multiple sheets and make navigation unnecessarily difficult.

Instead, the application should automatically recommend an output structure based on the data volume.

Excel capacity planner Small Growing Very large Illustrative data volumes Latest documents 45,000 4.3% of worksheet row capacity Revisions 180,000 17.2% of worksheet row capacity Transactions 620,000 59.1% of worksheet row capacity Recommended delivery NMDC_Master_Index.xlsx Latest document index and history directory; split further if hyperlink limits require it History workbooks METHODS — Project group 01.xlsx METHODS — Project group 02.xlsx TECH — Project group 01.xlsx TECH — Project group 02.xlsx Illustrative partition names, not calculated file counts. Actual partitioning depends on project sizes, row counts, hyperlink counts and performance limits. Complete internal index All approved documents, revisions and transactions retained regardless of Excel partitioning.

The partitioning strategy should follow the engineering data structure, preferably by project and main group, rather than arbitrary row numbers.

### 6. How large history archives would be organized

NMDC Document Index NMDC_Master_Index.xlsx └ INDEX └ HISTORY DIRECTORY └ DOCUMENT EXPLORER History METHODS 2642_History.xlsx 2171_History.xlsx 2172_History.xlsx TECH 2745_History.xlsx 3291_History.xlsx

Each history workbook would contain its relevant INDEX, REVISION HISTORY and TRANSACTION HISTORY tables, as applicable.

A History Directory in the master workbook would indicate where the complete history is stored.

Project Group Documents Revisions History workbook 2642 METHODS 1,240 3,720 Open history 2171 METHODS 860 2,580 Open history 2745 TECH 1,520 4,560 Open history

The application should keep all revisions and transactions belonging to a document together wherever possible. If a single project exceeds capacity, it should be divided into additional partitions by document identity.

If even the master INDEX exceeds capacity, the application should produce multiple master-index workbooks and a lightweight directory linking them.

All generated parts should belong to the same approved index version, with no missing or duplicated records between them.

### 7. Alternative solution — Excel Data Model

Excel Power Query and Power Pivot can work with datasets larger than the worksheet grid. Microsoft documents support for approximately two billion rows per Data Model table, although practical capacity depends heavily on memory and file size. Microsoft Support +1

Solution Ease of use Scalability Recommended use Multiple worksheets Excellent Limited Normal-sized indexes Project-based workbooks Very good High Large document registers Excel Data Model Moderate Very high Pivot tables and advanced analysis Application history explorer Very good High Direct revision and transaction navigation

I recommend retaining the Data Model as an optional advanced analytical output, rather than making it necessary for ordinary document searching.

Your separate Excel live-filter tool can continue working with the regular native tables.

### 8. Automatic capacity checks before export

Export validation Illustrative proposed delivery plan Worksheet row limits Within limits Hyperlink capacity Partition required Document history integrity Preserved Revision relationships Preserved Transaction history Preserved Source file references Retained Duplicate records across workbooks None detected Proposed export action Create the latest-revision index and partition the history into compatible workbooks after the user confirms the delivery plan.

The application should never silently truncate records, remove historical information or discard hyperlinks merely to fit Excel's limits.

### 9. Final recommended architecture

Complete approved internal index All documents, revisions, transactions and classifications Application Complete history navigation Excel output Latest index and historical registers Latest revisions Revision history Transaction history

This gives us the best of both approaches: the simplicity of the original Excel document register and the scalability of the new application.

REV 28 design changes:

INDEX contains the latest revision only. Separate Revision History and Transaction History sheets. Navigation between documents and previous revisions. Optional Document Explorer. Automatic capacity assessment and intelligent workbook partitioning. No loss of historical data.

This revises the previous V2 single-worksheet export design and should be formally recorded as a requirement change before implementation. The proposed Document Explorer, partition thresholds and cross-workbook navigation still require real Excel testing.

No production or repository changes have been made.

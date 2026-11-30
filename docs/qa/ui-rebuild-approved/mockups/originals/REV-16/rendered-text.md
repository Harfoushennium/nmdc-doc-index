# Original rendered text · REV 16

The Files page should behave like a professional desktop data grid, not a checklist.

I would combine the best features of three familiar interfaces:

Application Design feature to adopt Windows File Explorer Shift/Ctrl multi-selection, row highlighting and file details Microsoft Excel Compact tables, sortable columns and column filters Adobe Lightroom Classic Bulk inclusion and exclusion without deleting original files

Lightroom is a particularly useful reference because it separates selecting items from deciding which items to process. It supports both consecutive and nonconsecutive multi-selection. helpx.adobe.com +1

### Files page — REV 16

### Interactive desktop mockup

Try the following directly in the table: click a row, hold Shift and click another row, then click Exclude . You can also use Ctrl + Click to select separate rows.

Code execution is disabled for this workspace.

The prototype supports actual Shift/Ctrl row selection, keyboard navigation, sortable columns, filtering, bulk inclusion and exclusion, and undo. The sidebar illustrates the overall layout; this prototype specifically tests the Files page.

### 2. Selection controls

The important distinction is between highlighting rows and including files in the extraction .

Highlighted row Selected for applying an action. Highlighting does not change the file's inclusion status. Checked row File included in the extraction. Unchecked row File excluded from the current extraction.

### 3. Keyboard and mouse controls

Control Function Click Select one row Shift + Click Select a consecutive range Ctrl + Click Select or deselect individual rows Ctrl + A Select all visible rows Shift + Arrow Extend the selected range Space Toggle inclusion of selected files Delete Exclude selected files, without deleting them Right-click Display available file actions Esc Clear row selection Undo Restore the previous inclusion decision

These controls will make reviewing hundreds of files considerably easier.

### 4. Final production table columns

I suggest the following default column arrangement.

Include File name Project No. Main group Modified date Status Register.xlsx 2642 METHODS 28/11/2026 Modified Register OLD.xlsx 2642 METHODS 12/09/2026 Duplicate Deliverables.xlsx 2171 TECH 26/11/2026 New

Additional capabilities should include resizable and reorderable columns, persistent column widths, frozen headers, sorting, column filters and an optional file-details panel.

The full folder path, worksheet information, file size and other technical metadata should be available in the details panel rather than occupying unnecessary table space.

### 5. UI/UX design principles to carry forward

Use compact professional data grids instead of large individual cards. Support standard Windows keyboard and mouse interactions. Enable bulk actions wherever multiple items can be selected. Keep frequently used actions visible in a compact toolbar. Show details only when requested. Display selected, included and excluded counts separately. Use Undo for reversible selection decisions. Keep the primary next-step button clearly visible.

I recommend using this same data-grid interaction model throughout the Files, Classification and Review pages, so the user does not need to learn a different method of selecting and managing information on every page.

The proposed Delete shortcut only excludes files. Removing previously approved records remains a separate, explicitly approved operation. The prototype uses illustrative data; no source files or repository code have been modified.

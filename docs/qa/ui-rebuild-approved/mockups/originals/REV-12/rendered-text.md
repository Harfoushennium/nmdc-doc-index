# Original rendered text · REV 12

The previous design has too many controls for a simple task. Selecting source folders should feel like adding attachments to an email: browse, add, select or remove.

I suggest eliminating the second checkbox column, removal confirmation window, expandable folder hierarchy and unnecessary statistics from the source selection area.

### Source Data — Concept 12

A compact, editable list of source locations with one checkbox per folder and a direct removal button.

### Interactive mockup

Interactive source selection prototype Source data Add folders Folder location METHODS D:\NMDC\DATA\METHODS TECH D:\NMDC\DATA\TECH 2 of 2 folders selected Start search Try Add folders, navigate into DATA using the arrow, select METHODS and TECH together, or remove a folder using ×.

### Recommended behaviour

Add folders Opens a separate native Windows folder picker. Supports selecting multiple folders and pasting a folder path. Checkbox Controls whether the folder is included in the current operation. Remove Immediately removes the location from the list, with an Undo option. It does not delete physical files or approved records. Remember sources automatically When updating an existing index, restore its previously configured folders and selections.

### Position within the Dashboard

The entire source selection section should occupy minimal space, leaving sufficient room for the Dashboard and classification statistics.

My preference is this simplified design: one Add button, one checkbox per folder, one remove icon and one search button. Folder discovery, duplicate detection, recursive scanning and classification happen in the background.

The mockup simulates the folder picker; native Windows multi-folder selection still needs technical verification. No implementation changes have been made.

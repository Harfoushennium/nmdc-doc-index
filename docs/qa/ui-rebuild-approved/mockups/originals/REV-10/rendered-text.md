# Original rendered text · REV 10

Agreed. We should remove duplicated controls where the dropdown already provides the same functionality.

The Source Data section also needs a more practical design. It should resemble a file manager rather than a configuration form.

### Dashboard — Concept 10

### Proposed improvements to source selection

One Browse button to add source locations. Automatically discover eligible subfolders and Excel files. Display selected folders in a compact table. Use the header checkbox to select or deselect all folders, eliminating separate buttons. Display the number of Excel files in each folder. Automatically identify source groups instead of requiring manual classification during folder selection. Allow users to expand a folder to inspect its contents. Remember previous source selections for future updates.

### Interactive mockup

Try adding a source folder, expanding its contents, selecting individual folders and switching between new search and update modes.

Interactive desktop prototype — REV 10 NMDC Document Index Dashboard Classification Review Results History Settings Dashboard New Search Update Existing Index Source data Browse Select source location DATA Additional Registers Archived Projects Simulated Windows folder picker Cancel Select folder Selected folders 2 / 2 Discovered Excel files 56 Folder / location Files METHODS DATA\METHODS 24 TECH DATA\TECH 32 Selected folders ready Start New Search Index overview New search results Projects — Documents — METHODS — TECH — View all projects Previous index — inactive 8 projects · 7,662 documents Original source files protected NMDC V2 Design simulation using illustrative source locations and project figures. No actual folders or Excel files are accessed.

### Source data — additional proposed functionality

I suggest introducing an expandable folder hierarchy, similar to Windows Explorer, so the user does not have to add every subfolder individually.

Expandable folder selection 56 / 56 files selected Folder structure Selected files DATA 56 / 56 METHODS 24 / 24 Project 2642 8 / 8 Project 2171 10 / 10 Project 2172 6 / 6 TECH 32 / 32 Try expanding folders and selecting individual project folders. The selection count updates automatically.

I prefer this expandable tree-table design over a flat folder list. It is particularly useful when the source data contains many projects and nested folders.

The user selects the main directory once, and the application discovers its structure. The user can then easily decide which parts to include.

The production application would also prevent duplicate scanning of overlapping parent and child folders, distinguish unavailable folders from empty folders, and preserve previously approved data when a source is temporarily deselected.

These are proposed improvements only. The Dashboard, project-group statistics and simplified sidebar remain part of the design.

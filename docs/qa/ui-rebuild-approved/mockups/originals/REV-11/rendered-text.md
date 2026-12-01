# Original rendered text · REV 11

The previous design placed the Remove Folder action inside the three-dot menu, making it unnecessarily difficult to find. The folder picker was also too simplified.

Both functions should be directly accessible from the source table toolbar, similar to Windows File Explorer.

### Source Data — Concept 11

Try the Add Folder , Remove Selected and folder picker controls in this revised mockup.

Interactive source selection prototype Source Data 2 folders Add Folder Remove Selected Source folder Excel files Remove METHODS D:\NMDC\DATA\METHODS 24 TECH D:\NMDC\DATA\TECH 32 Included folders 2 / 2 Excel files in selected folders (before deduplication) 56 Start Search Select source folder Locations Local disk NMDC Projects Archive Name Type METHODS Folder TECH Folder Selected folder D:\NMDC\DATA Cancel Select Folder The folder picker simulates Windows Explorer. The actual application should use the native Windows folder selection dialog, including address-bar navigation. No real files are accessed or deleted.

### Folder management behaviour

Action Result Add Folder Opens the native Windows folder picker Uncheck folder Temporarily excludes it from processing Recheck folder Includes it again Remove Selected Removes the folder from the configured source list Select Folder Adds the chosen location and discovers eligible Excel files

Remove Folder must never delete the actual folder from the computer. It only removes that location from the application's source configuration.

For the final implementation, I would further simplify the table by using normal row highlighting with Ctrl/Shift multi-selection for removal, instead of the additional Remove checkbox column shown in this interactive prototype.

That would leave only one checkbox column for controlling which folders are included in the search, making the interface cleaner.

# Original rendered text · REV 08

Good improvement. The Dashboard should be context-sensitive , displaying information relevant to the selected operation while keeping previous results available in the background.

I would also introduce a project portfolio overview, allowing you to see all indexed projects, their names and the number of documents associated with each project.

### Dashboard — Concept 08

### Interactive mockup

Try switching between New Search and Update Existing Index . Notice how the previous Dashboard becomes faded when starting a new search.

Click Projects to explore the complete project list, or select an individual project to see its breakdown.

Interactive desktop prototype NMDC Document Index WORKSPACE Dashboard Sources Classification Review Results History Settings Dashboard Workspace 01 New Search Create a new index Update Existing Index Continue previous results SOURCE DATA No source selected Select the source registers Browse Start New Search New search dashboard Ready for a new search Statistics will appear after extraction. Previous index — inactive NMDC_DOCUMENT_INDEX.xlsx Projects 8 Documents 7,662 Revisions 10,978 Transactions 40,494 Not included in this new search. Previous results remain protected. Open new Excel Original source data protected NMDC V2 All project names, project counts and update figures are illustrative. Existing document, revision and transaction totals come from the previous recorded walkthrough.

### 2. Project portfolio visualization

In addition to displaying the total number of projects, I suggest providing an interactive project treemap . The size of each rectangle represents the number of documents associated with that project.

This provides a quick visual understanding of the distribution of documents across projects.

Project distribution 8 projects · 7,662 documents 2642 3291 2171 2172 2722 2745 2801 2910 Project 2642 Pipeline installation 24.3% of indexed documents 1,860 Illustrative project distribution. Select a project below the chart to inspect it.

The production version could allow clicking directly on each rectangle to explore its project classification.

### 3. Dashboard behaviour according to operation

Dashboard component New Search Update Existing Index Existing index file selection Hidden Active Source selection Active, select new Active, previous location remembered Previous index statistics Faded, read-only Active Previous project list Inactive Active New extraction statistics Active after search Not applicable Updated index comparison Hidden Active after update check Project portfolio New results only Existing and proposed results Classification New results only Existing or proposed results Excel output Create new file Update existing or save a copy

Faded information must not respond to clicks, be included in new-search calculations or be mistaken for current results.

### 4. Design decisions recorded so far

Persistent collapsible left sidebar New Search and Update Existing Index side by side Source selection directly on the Dashboard Existing and proposed index comparison Context-sensitive Dashboard Inactive previous information faded during a new search Project count, number and name Expandable visual project portfolio Direct access to individual project classification

My additional recommendation is to use the project treemap as a compact Dashboard visualization and provide the full expandable project list when the user clicks the Projects card. This avoids overcrowding the Home page.

The mockup remains a design simulation. Actual project names, counts and classification breakdowns must be calculated from the selected index, and staged results must remain separate from approved results. No implementation has been made.

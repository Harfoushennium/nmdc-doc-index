# Original rendered text · REV 19

Exactly. This example highlights an important limitation of the previous rule builder: the user should not have to create a separate rule for every vessel.

We need a new classification method called Search List Matching , where the user creates a list of recognizable names and the application automatically searches for them in the extracted information.

The same feature could be used for vessels, equipment, offshore platforms, pipelines, clients, contractors and other engineering classifications.

### 1. Example — Vessel Name classification

The user creates a new classification with the following configuration.

Setting User selection Classification name Vessel Name Classification method Search List Matching Search within Document Title, Document Number, Worksheet Name, Source File Name Search list Vessel Register Matching behaviour Detect all matching vessels Include in Excel Yes Excel column heading Vessel Name Multiple matches Separate by semicolon No match Leave blank

Instead of creating dozens of individual rules, the user maintains one reusable Vessel Register containing vessel names and their alternative names.

### 2. Interactive mockup — Search List Builder

Try adding another vessel, modifying its alternative names, changing the fields to search and editing the sample document titles. The Excel preview automatically recalculates.

NMDC classification builder — REV 19 Classification / Search List Matching Classification name Classification method Search List Matching Search list Matching settings Excel preview List entries 5 Matched documents 6 Multiple matches 2 Add vessel Paste list Copy list Official name Alternative search names Matches 2 2 2 1 1 All alternative names are converted to the corresponding official vessel name in the final Excel column. Configure matching Save classification configuration Interactive simulation. Vessel names and document records are examples, not a verified fleet register or extracted project data. Click a document number in the preview to see how its vessel name was detected.

### 3. How the application detects vessel names

The search list should contain the official vessel name and any alternative spellings commonly used in engineering documents.

Official vessel name Alternative search names SEP-650 SEP 650, SEP650 SEP-450 SEP 450, SEP450 DLB-1000 DLB 1000, DLB1000 SAFEEN 3000 SAFEEN-3000, SAFEEN3000 NPCC 202 NPCC-202, NPCC202

For example, regardless of whether the document title contains SEP-650, SEP 650 or SEP650, the application writes SEP-650 in the final Excel column.

If multiple vessels are detected, all names can be included in the same cell. This avoids duplicating the original document, revision or transaction rows.

### 4. Search List Library

I suggest introducing a reusable library of search lists within the Classification configuration.

Search List Library Vessel Register Output: Vessel Name Marine Equipment Output: Equipment Type Offshore Platforms Output: Platform Name Pipeline Register Output: Pipeline Reference Contractors and Clients Output: Company Name Installation Activities Output: Activity Type

The user should be able to populate these lists through manual entry, copying and pasting from Excel, importing an existing Excel or CSV file, or reusing a previously saved list.

There should be no need to enter hundreds of names individually.

### 5. Automatic discovery of new vessel names

We can improve this further by allowing the application to suggest possible new vessel names that are not already included in the search list.

Suggested new entries Illustrative discovery results Possible vessel name Occurrences JUB-100 4 documents DLB-1600 8 documents SAFEEN 2000 12 documents SEP-750 3 documents Add selected to search list Separate simulation of candidate discovery. Suggested names must be verified by the user before being added.

The application could identify candidates based on recognizable naming patterns, existing vessel prefixes, repeated terminology and optional AI-assisted discovery.

However, routine searches should remain deterministic and should not depend on an AI model.

### 6. Different classification methods

The user should be able to choose the most suitable method when creating any new classification.

Classification method Example Search List Matching Detect vessel names from a vessel register Conditional Rules Title contains "rigging" → Rigging Sketch Pattern Extraction Extract pipeline diameter from 48-inch Pipeline Direct Extraction Copy the value from a selected source column Derived Value Extract year from document revision date Manual Assignment User assigns an engineering package Combined Method Search list combined with additional conditions

This makes the application much more flexible. Adding a new classification does not require a software update.

### 7. Classification creation workflow

1 Create classification Enter its name 2 Choose method Search list, rules, patterns or extraction 3 Configure Select search fields and matching behaviour 4 Preview Inspect detected values and affected documents 5 Add Excel column Choose column heading and position 6 Save and reuse Retain the configuration for future updates

I recommend making Search List Matching one of the primary classification methods , rather than treating it as an advanced rule configuration.

The mockup demonstrates actual list-based matching against sample extracted fields. Excel/CSV list import, automatic candidate discovery and persistent shared registers are proposed capabilities that still need implementation. Searching inside the full contents of referenced engineering documents would require a separate document-content extraction capability; it is not assumed to be available in the current index.

No repository changes have been made.

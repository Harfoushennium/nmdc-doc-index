# Original rendered text · REV 24

Agreed. There is no need to create a separate condition for every keyword when the search field, matching behaviour and assigned value are the same.

We should introduce Contains any of and Contains all of , with multiple keywords in a single condition.

We should also replace the large individual rule cards shown in your screenshot with a compact rule table. This will make managing dozens of classification rules much easier.

### Conditional Rules — REV 24

### Interactive mockup

Try adding multiple keywords to a rule, changing the matching behaviour and checking the live results.

NMDC · Classification rule editor Classification / Discipline Define Detection Configure Requirements Preview Excel output Rule results Inspect the impact of your classification rules. Populated 8 No match 1 Conflicts 1 Live preview 10 documents All results Document title Discipline Pipeline installation procedure Pipeline Subsea spool installation Pipeline Topside lifting procedure Installation Bridge installation procedure Installation Structural fabrication drawing Structural Riser stress analysis Pipeline Jack-up barge mooring procedure Marine Equipment selection report — Jacket and pipeline installation Conflict: Pipeline / Installation Flowline alignment drawing Pipeline Back to rules Review results Interactive rule editor demonstration. Changes recalculate the sample classification results immediately.

### Multiple keyword matching options

Matching option Example Behaviour Contains any of Pipeline, Riser, Spool At least one keyword must match Contains all of Pipeline, Installation Every keyword must match Contains none of Cancelled, Superseded None of the keywords may appear Equals any of PRO, DWG, CAL Exact match to any listed value Starts with any of SEP, DLB, JUB Matches any listed prefix Ends with any of .xlsx, .xlsm Matches any listed ending

### Complex conditions remain available

We retain the previous detailed conditions, but only introduce them when the user needs to combine different search fields or matching behaviours.

Example of an advanced rule Document Title contains any of Pipeline OR Flowline OR Riser OR Spool AND Source Group equals METHODS AND Document Title contains none of Cancelled Superseded THEN ASSIGN Discipline = Pipeline

### Further simplification

The compact rule table should become the standard interface, with the detailed rule editor appearing only when the user selects a rule.

Previous design New design One condition per keyword Multiple keywords per condition Large cards for every rule Compact rule table All rule details visible Details of selected rule only Repeated search-field selection One search field for multiple keywords Long vertical scrolling Compact workspace Individual keyword entry Bulk copy and paste from Excel Complex conditions always visible Introduced only when requested

This is the correct way to simplify the interface without sacrificing functionality.

The proposed change preserves rule priorities, AND/OR combinations, conflict detection and multiple search fields. The mockup demonstrates multi-keyword matching and one optional additional condition; the full multi-condition editor from REV 23 remains part of the design. No production changes have been made.

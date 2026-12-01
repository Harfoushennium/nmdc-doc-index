# Original rendered text · REV 22

The previous design exposes too many configuration options at once. We should retain the powerful classification engine but significantly simplify how the user interacts with it.

Instead of asking the user to understand classification methods, hierarchy levels, conditional rules and matching priorities, the application should ask three simple questions:

What information do you want to identify? How should the application find it? Are the results correct?

Everything else should be handled automatically or made available through Advanced Settings.

### Classification — simplified design REV 22

I propose replacing the four tabs with a single workspace containing a list of classifications on the left and their results on the right.

The normal workflow becomes Add → Detect → Review → Done .

### Interactive mockup

Try resolving the missing vessel names, accepting legitimate blanks and creating a new classification. The interface only displays the controls relevant to the current task.

Code execution is disabled for this workspace.

### What has changed?

Previous design Simplified design Four separate tabs One classification workspace Seven technical methods displayed together Simple choices based on what the user wants Separate completeness dashboard Missing-value counts beside each classification Separate configuration workspace Edit detection directly from the results Complex rule editor Simple editable lists and keywords Separate Excel configuration tab Preview Excel button Multiple configuration decisions Sensible defaults with additional options hidden

### Creating a classification should be this easy

1 What do you want to find? Vessel Name 2 Provide the names to search for SEP-650 SEP-450 DLB-1000 SAFEEN 3000 3 Check the result Document title Vessel Name SEP 650 setup procedure SEP-650 Topside lift using DLB1000 DLB-1000 SEP-750 relocation To review

That's all the normal user needs to understand.

### Keep advanced capabilities available

Always visible Classification names, document counts, missing values, detection results, bulk corrections and Add Classification. Available when needed Complex conditions, rule priorities, classification hierarchy, reusable search libraries, pattern extraction, derived fields, custom Excel headings and applicability conditions.

We should simplify the interface, not reduce the application's capabilities.

REV 22 demonstrates the simplified daily workflow, including list matching, keyword classification, direct extraction, manual assignment, bulk selection, blank acceptance and Excel preview. Advanced classification methods from REV 21 remain part of the proposed design, but are intentionally not exposed in this simplified demo.

The sample data and detection are illustrative. No production implementation has been changed.

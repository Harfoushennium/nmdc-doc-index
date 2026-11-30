# Original rendered text · REV 23

You're right. REV 22 simplified the application by removing capabilities from the interface. That is not the right approach.

We should return to the functionality of REV 21 and redesign the order in which the user encounters the options .

The application should use progressive disclosure: introduce options at the relevant stage, fade options that are not currently applicable, and keep previously completed steps accessible for modification.

### Classification Studio — REV 23

### 1. Guided design concept

Define What information do you want to identify? Completed Detection How should the application find it? Completed 3 Configure Define search lists, rules and matching conditions. Current step 4 Requirements When must the classification contain a value? 5 Preview & review Inspect matches, blanks, conflicts and affected documents. 6 Excel output Configure the resulting Excel column.

The user can see the entire journey without having to deal with all its details simultaneously.

For an experienced user, completed stages can be reopened directly. For a new user, the application guides them through each stage with examples, sensible defaults and a clear Next button.

### 2. Full interactive mockup

Start with Vessel Name → Edit detection to see the staged configuration of an existing classification. Alternatively, click Add classification to experience the guided creation process from the beginning.

All seven classification methods remain available. The interface reveals their specific controls only after the user selects the relevant method.

Code execution is disabled for this workspace.

### 3. How options are introduced to the user

Stage Visible options Options introduced later Define Classification name and examples Detection methods Detection Seven methods described in simple language Method-specific configuration Configure Relevant rules, lists or extraction settings Completeness requirements Requirements Always required, conditional or optional Result review Preview Matches, missing values, conflicts and bulk corrections Excel configuration Excel output Column heading, inclusion and blank representation Final review and approval

For example, when creating a Vessel Name classification, the user never needs to configure pattern extraction, derived values or unrelated conditional rules.

However, these capabilities remain available when needed.

### 4. Fading and visual guidance

Completed options Remain accessible for inspection and modification. Current options Highlighted and fully interactive. Upcoming options Visible but faded until the relevant stage. Advanced options Expandable within the relevant stage, not buried in general application settings.

### 5. Capabilities retained

All seven classification methods Detection Dynamic fields and hierarchy levels Define / Manage Search lists and alternative names Configure Reusable search-list library Configure Bulk paste from Excel Configure Multiple AND/OR conditions Configure Rule priority, enabling and disabling Configure Pattern extraction Configure Conditional applicability Requirements Missing-value and conflict review Preview Manual classification and valid blanks Preview Before-and-after comparison Preview Custom Excel columns Excel output Column inclusion and ordering Excel output Visual grouping and distribution Main workspace Bulk selection and drag-and-drop Main workspace Undo and restore decisions Main workspace

### 6. Design principles to adopt throughout the application

This approach should not be limited to Classification. It should become the general UI/UX philosophy for the complete NMDC Document Index application.

Retain functionality rather than remove it to simplify the interface. Introduce options progressively in a logical working sequence. Fade unavailable or not-yet-relevant controls. Keep advanced options within their relevant context. Provide immediate previews and feedback. Allow experienced users to revisit configuration stages directly. Use compact tables, bulk selection and consistent keyboard shortcuts.

Simple to learn, powerful to use. That should be the objective.

REV 23 retains the principal capabilities of REV 21 while introducing staged configuration. Native Excel/CSV file import, unrestricted custom patterns, dependencies between classification fields, dedicated group merge operations and persistent configuration storage still need further design and implementation. The reusable lists in this demo operate in memory, and the candidate-discovery example is limited to recognizable vessel codes.

No repository or production application changes have been made.

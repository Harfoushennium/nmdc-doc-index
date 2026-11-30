# Original rendered text · REV 18

The Classification page needs to provide more than the ability to move documents between existing groups. It should allow the user to build, modify and extend the classification system without coding or editing technical mapping tables.

I suggest separating Classification into three working views within the same sidebar page.

Explore Inspect existing groups and classified documents. Customize Create classification fields and modify automatic rules. Excel Preview See how classifications appear as columns in the final workbook.

### 1. Dynamic classification structure

The existing classification hierarchy should not restrict the user to four predefined levels.

For example, the user could start with the following structure and extend it at any time.

Classification field Excel output column Main Group Main Group Discipline Discipline Category Category Subcategory Subcategory Installation Phase Installation Phase Engineering Package Engineering Package Document Purpose Document Purpose Installation Phase, Engineering Package and Document Purpose are examples of additional user-defined classifications.

Each classification field can have its own rules, its own position in the hierarchy and its own corresponding Excel column. It can also be used as an independent classification without becoming another level in the hierarchy.

### 2. Interactive classification builder — REV 18

Try this workflow in the mockup:

Click Add classification and create a field called Installation Phase . Create a rule: Document Title contains installation → Installation Phase = Installation . Preview the affected documents and save the rule. Open Excel Preview to see the new column and its automatically populated values.

You can also modify existing rules, disable them and change their priority.

Code execution is disabled for this workspace.

The preview recalculates using the rules you enter. It is not limited to preconfigured demonstrations. You can create different classification names, matching conditions and output values within the sample dataset.

The green Excel column headings identify newly added classifications.

### 3. Easy rule creation

The user should create rules using simple sentences, rather than formulas, code or keyword-mapping tables.

Every rule follows the same principle:

WHEN Document Title contains Rigging AND Source Group equals METHODS THEN ASSIGN Category Rigging Sketches

The user should be able to create conditions using any applicable extracted field, including document number, title, project number, source filename, worksheet name and existing classification values.

Available matching options should include Contains, Equals, Starts with, Ends with, Does not contain and Is empty, with the ability to combine multiple conditions using AND or OR.

### 4. Create rules directly from documents

This is an important improvement to the workflow. The user should not need to open Customize every time an incorrect classification is identified.

For example, right-clicking a document or a group of selected documents should provide these options:

View document details Move to another group Create classification rule Modify applied rule Find similar documents Restore original classification

When selecting Create classification rule , the application should automatically populate the rule editor with relevant information from the selected documents.

The user only needs to adjust the conditions, specify the classification value and preview the affected documents.

### 5. Two types of new classifications

Not every additional classification should become another level in the classification tree.

Hierarchical classification Defines the grouping structure. METHODS └ Installation └ Procedures └ Pipeline Useful for discipline, category and subcategory. Independent classification Adds another dimension to the extracted data. Installation Phase Engineering Package Document Purpose Equipment Type Useful for Excel filtering, pivot tables and engineering analysis.

Both types can generate additional Excel columns. The independent classification is particularly important because it allows the user to enrich the extracted information without making the main classification hierarchy unnecessarily complicated.

### 6. Classification changes and automatic updates

User action Application behaviour Add classification Create a new classification field Add rule Automatically populate matching documents Modify rule Preview the effect on existing classifications Disable rule Temporarily stop applying it Change priority Resolve overlapping rules Rename classification Update its display name Change Excel heading Update the corresponding output column name Include in Excel Add the field to the final workbook Change field order Update the applicable hierarchy and output order Save configuration Retain the classification setup for future searches

Rules and classification settings should be retained with the index workspace. The user should not need to recreate them every time an index is updated.

### 7. Classification rules versus extracted fields

There is another useful distinction that we should establish now.

Type Example How it is populated Extracted field Document revision Read directly from source workbook Classification field Installation Phase Assigned using user-defined rules Derived field Revision year Calculated from extracted information Manual field Engineering remarks Entered by the user

All four types could eventually generate columns in the final Excel file.

However, adding classification fields should not require changing the extraction engine or application code.

### 8. Recommended final design

Classification capabilities Visual classification tree and document table Dynamic hierarchy levels Independent classification fields Visual rule builder without coding Create and modify rules directly from selected documents Multiple matching conditions Rule priority and conflict detection Live preview before applying changes Automatic Excel column creation Custom column names and ordering Reusable classification configurations

My recommendation is to make the application a configurable document consolidation engine, rather than an application with fixed classifications and fixed output columns.

The user defines what information is required, how it should be classified and which fields should appear in Excel.

The interactive prototype currently demonstrates classification-field creation, rule editing, two-condition rules, priority changes and dynamic Excel columns. More complex rule conditions, dependencies between classification fields, document-level overrides and persistent configurations remain proposed features.

I have kept the four existing classification columns mandatory in this mockup to preserve the current baseline. We can reconsider which fields are mandatory when discussing the final Excel structure.

No implementation or repository changes have been made.

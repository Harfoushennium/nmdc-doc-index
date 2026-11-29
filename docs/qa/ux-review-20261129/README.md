# Visible UX walkthrough — screenshot evidence

Written by: Codex / ChatGPT

Role: Visible test executor / evidence publisher

Published at the owner’s request for cross-harness discussion. These are original captured images, without synthetic UI or image edits. Screenshots contain project and folder information.

[Prioritized fix plan](../ux-review-and-fix-plan-20261129.md) · [Receiving harness brief](HANDOFF.md) · [HTML gallery](gallery.html) · [Verified test summary](review-environment.json)

GitHub renders the images below directly. Download/open gallery.html together with its screenshots directory for the standalone gallery. Frames 06 and 14 are transitions, not stable defect evidence.

## 01-dashboard-empty

UX01: Empty dashboard lacks a clear first step.

![01-dashboard-empty](screenshots/01-dashboard-empty.png)

## 02-sources-empty

UX01: Scan actions are available before choosing a source.

![02-sources-empty](screenshots/02-sources-empty.png)

## 03-scan-before-source-feedback

UX02: Missing-source validation appears as a warning.

![03-scan-before-source-feedback](screenshots/03-scan-before-source-feedback.png)

## 04-data-picker

UX10: Tree-only source folder picker; private folder names are visible.

![04-data-picker](screenshots/04-data-picker.png)

## 05-source-selected

UX02: Source is selected but the previous warning remains.

![05-source-selected](screenshots/05-source-selected.png)

## 06-scan-running

Transition frame immediately after starting scan; not used alone as defect evidence.

![06-scan-running](screenshots/06-scan-running.png)

## 07-scan-status

UX02/03: Running scan has stale warning and little useful progress detail.

![07-scan-status](screenshots/07-scan-status.png)

## 08-scan-complete

UX03: Completed scan shows a large technical JSON result.

![08-scan-complete](screenshots/08-scan-complete.png)

## 09-review-default

UX04: Tall file-review cards and weak action hierarchy.

![09-review-default](screenshots/09-review-default.png)

## 10-record-differences

UX04: Record changes initially use opaque event IDs.

![10-record-differences](screenshots/10-record-differences.png)

## 11-record-detail-fields

UX04: Before/after comparison exists but technical fields lead.

![11-record-detail-fields](screenshots/11-record-detail-fields.png)

## 12-review-choices-saved

UX04: Saved choices enable approval; saved-state summary is weak.

![12-review-choices-saved](screenshots/12-review-choices-saved.png)

## 13-approval-confirmation

UX04: Generic confirmation omits approval impact counts.

![13-approval-confirmation](screenshots/13-approval-confirmation.png)

## 14-approval-waiting

Transition frame after approval; temporary blank content, not a stable error.

![14-approval-waiting](screenshots/14-approval-waiting.png)

## 15-review-after-approval

UX05: Successful approval leads to a misleading rescan instruction.

![15-review-after-approval](screenshots/15-review-after-approval.png)

## 16-dashboard-populated

UX09: Populated dashboard overflows on a long version identifier.

![16-dashboard-populated](screenshots/16-dashboard-populated.png)

## 17-index-default

UX06: Identity fields are offscreen in the default index.

![17-index-default](screenshots/17-index-default.png)

## 18-index-search-results

Working filtered search: 191 events. All-fields scope requires clearer explanation.

![18-index-search-results](screenshots/18-index-search-results.png)

## 19-export-configuration-top

UX07: Export starts with a long technical column configuration.

![19-export-configuration-top](screenshots/19-export-configuration-top.png)

## 20-export-action-at-bottom

UX07: Download actions appear after the 38-column reorder list.

![20-export-action-at-bottom](screenshots/20-export-action-at-bottom.png)

## 21-export-generation

Export reached the native Save As dialog; this is not a loading-state screenshot.

![21-export-generation](screenshots/21-export-generation.png)

## 22-save-as-dialog

UX10: Native Save As with a generic suggested filename.

![22-save-as-dialog](screenshots/22-save-as-dialog.png)

## 23-after-save-bottom

UX08: Export saved, but success feedback is offscreen.

![23-after-save-bottom](screenshots/23-after-save-bottom.png)

## 24-export-success-message

UX08: Success notification appears at the top in warning-like yellow.

![24-export-success-message](screenshots/24-export-success-message.png)

## 25-export-opened-in-excel

UX11: Actual Excel output opens; metadata-first ordering persists.

![25-export-opened-in-excel](screenshots/25-export-opened-in-excel.png)

## 26-rules-administration

UX12: Rules expose raw configuration fields.

![26-rules-administration](screenshots/26-rules-administration.png)

## 27-history

UX12: History uses raw IDs and timestamps.

![27-history](screenshots/27-history.png)

## 28-settings

UX12: Settings leads with migration; destructive recovery sits beside routine actions.

![28-settings](screenshots/28-settings.png)

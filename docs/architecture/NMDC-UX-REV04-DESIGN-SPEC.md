# NMDC Document Index — REV04.5 UI/UX Design Specification

- **Specification ID:** `NMDC-UX-REV04.5`
- **Status:** Owner-Approved Mockup Specification (Ready for Implementation on `feature/nmdc-ux-rev32`)
- **Supersedes Visual Layer Of:** `RC-NMDC-UX-001 v1.0` (`docs/architecture/RC-NMDC-UX-001-v1.0.md`) while preserving **100% functional & safety parity (`R01–R28`)**
- **Reference Prototype:** `docs/qa/rc-nmdc-ux-001/NMDC_Interactive_Mockup_REV04.zip` (`NMDC_Interactive_Mockup_REV04.html`)
- **Design System Inputs:** Apple macOS HIG Soft Graphite Palette + Owner REV04 Explorer Recommendations + `ui-ux-pro-max-skill` Audit

---

## 1. Design Goals & Non-Negotiable Principles

1. **Non-Coder Friendly First:** Every screen answers one clear question in plain English without exposing developer jargon, internal file paths, or multi-panel clutter.
2. **Zero Feature Deletion (100% `RC-NMDC-UX-001` Parity):** All `R01–R28` capabilities remain accessible via **progressive disclosure** (expandable `<details>`, slide-over inspector drawer, 6-stage wizard modal, floating bulk bar, and tabbed Settings).
3. **Read-Only `DATA/` Guarantee:** Source folders and Excel registers are strictly read-only. Disk-mutating Copy/Move operations from external file-manager references are intentionally excluded; the app only controls **Include / Exclude in Index Run** and **Excel Export Delivery**.
4. **No Flatness — Tactile Layered Depth:** Clear visual separation between canvas, sidebar, elevated cards, recessed filter wells, sticky table headers, raised tactile buttons, and shaded 3D SVG icons.
5. **Minimal Scrolling & Resizable Workspace:** Zero horizontal scrolling at `1366×768` across all screens, compact vertical density, and **drag-to-resize** left sidebar and right inspector drawer.

---

## 2. Color System — Apple macOS HIG Soft Graphite Palette

### 2.1 Dark Mode (Default — Never Pitch-Black)
| Token | Value | Role |
|---|---|---|
| `--bg` | `#19191b` | Primary workspace canvas (soft Apple graphite, zero harsh black glare) |
| `--bg-elev` | `#222225` | Cards, topbar, footer, sidebar chrome |
| `--bg-panel` | `#2a2a2e` | Secondary controls, segmented bars, popovers |
| `--bg-hover` | `#333338` | Hover highlight on buttons, rows, and nav items |
| `--bg-input` | `#1e1e21` | Recessed search inputs and filter wells |
| `--border` | `#34343a` | Crisp 1px surface separation |
| `--border-strong` | `#46464f` | Interactive control borders and active edges |
| `--ink` | `#f5f5f7` | Primary high-contrast text (WCAG AAA on graphite) |
| `--ink-soft` | `#d1d1d6` | Secondary readable body text |
| `--muted` | `#98989f` | Supporting hints and metadata |
| `--accent` | `#0a84ff` | Apple System Blue (primary actions, focus rings, active step) |
| `--accent-soft` | `rgba(10,132,255,.18)` | Active step / selected card tint |
| `--green` | `#30d158` | Apple System Green (approved, ready, included) |
| `--amber` | `#ff9f0a` | Apple System Amber (attention, held, superseded) |
| `--red` | `#ff453a` | Apple System Red (unreadable, danger, blocked) |
| `--purple` | `#bf5af2` | Apple System Purple (version/status badges) |

### 2.2 Light Mode (Apple macOS Light)
| Token | Value | Role |
|---|---|---|
| `--bg` | `#f5f5f7` | Soft Apple off-white canvas |
| `--bg-elev` | `#ffffff` | Crisp elevated white cards |
| `--bg-panel` | `#ebebf0` | Recessed toolbars and segmented tracks |
| `--bg-hover` | `#e2e2e8` | Hover state |
| `--border` | `#d8d8df` | Subtle hairline borders |
| `--ink` | `#1d1d1f` | Apple primary charcoal text |
| `--accent` | `#007aff` | Apple Light System Blue |
| `--green` / `--amber` / `--red` | `#248a3d` / `#b25000` / `#d70015` | High-contrast AA/AAA semantic states |

---

## 3. Layered Depth & Tactile Elevation System

- **Cards & Tables:** Elevated with `box-shadow: var(--shadow-sm)` (`0 2px 6px rgba(0,0,0,.32), 0 1px 0 rgba(255,255,255,.04) inset` in dark mode) and `1px solid var(--border)`.
- **Recessed Filter Well (`.filter-bar`):** Sunken `var(--bg-input)` strip inside the Files card with inset shadow to visually separate the **Top Action Bar** from the **Filter Area** and **Data Grid**.
- **Raised Tactile Buttons:** Subtle top-to-bottom vertical gradient (`linear-gradient(180deg, ...)`), `1px` top highlight sheen, and crisp drop shadow; `.primary` buttons use an Apple Blue gradient with soft blue glow and subtle `translateY(-1px)` hover lift.
- **Shaded 3D Vector Badges:** Folder, Excel register, and locked-file icons render inside rounded `26×26` tinted badges with subtle inner top sheen and drop shadow.

---

## 4. Shell Layout, Resizable Panels & Scroll Control

### 4.1 Workspace Architecture
- **Left Guided Sidebar (`--sidebar-w: 224px`, resizable `175px–360px`):**
  - 5-step numbered guided workflow (`1. Start`, `2. Files`, `3. Organize`, `4. Review`, `5. Export`) with live amber/green status pills.
  - Bottom utility group: `History`, `Settings`, and `Compact menu` collapse toggle (`68px` icon-only rail).
  - **Drag-to-Resize Handle (`#sidebar-resizer`):** 6px right-edge drag handle (`col-resize`), auto-collapses below `110px`, **double-click resets to `224px`**. Width persists in `localStorage`.
- **Sticky Topbar (`54px`):** Current screen title + plain-English subtitle on the left; `Quick Jump (Ctrl+K)`, revision pill, `Light/Dark` theme toggle, and `Need Help?` button on the right.
- **Main Workspace:** Single fluid container with `overflow-x: hidden`, `scroll-padding-top: 64px; scroll-padding-bottom: 76px`, and compact padding so primary tables fit cleanly inside `1366×768` with **zero horizontal scrolling**.
- **Sticky Bottom Action Bar (`56px`):** Step progress hint on the left; primary Next/Back workflow actions on the right.
- **Right Slide-Over Inspector Drawer (`--drawer-w: 460px`, resizable `340px–85vw`):**
  - **Drag-to-Resize Handle (`#drawer-resizer`):** Left-edge drag handle (`col-resize`), **double-click resets to `460px`**.

---

## 5. Files Explorer & Data Grid Specification (REV04)

1. **Top Action Bar (Single Compact Row):**
   - Left group: `Select matching (N)`, `Deselect matching`, `Invert`, `Undo`, `Redo` (with undo/redo history stacks).
   - Right group: Live `included / filtered` badge + primary `Scan Selected` button.
2. **Recessed Search & Vertical Multi-Select Filter Toolbar:**
   - Instant search input (`Search registers…`).
   - **Vertical Multi-Select Popovers** (never expand horizontally or shift row height):
     - `Search in · N ▾` (multi-select columns: File name, Project No., Folder path, Worksheet).
     - `Status · All / N ▾` (multi-select checkboxes: Changed, New, Unchanged, Superseded, Unreadable).
     - `Group · All / N ▾` (multi-select checkboxes: METHODS, TECH).
   - Popovers toggle `aria-expanded` cleanly and close on outside click or `Escape`.
3. **Compact Active Filter Chips:**
   - Displayed immediately beneath the filter bar whenever any search/status/group filter is active (e.g., `Status: Changed ×`, `Group: TECH ×`, plus `Clear all`).
4. **Tri-State Header Checkbox (Option C — All Filtered Items):**
   - Checkbox in the first column header acts on **all currently filtered items** (not just the visible viewport slice and not unfiltered hidden rows):
     - **Unchecked** = 0 filtered items included
     - **Checked** = all filtered items included
     - **Indeterminate** = some filtered items included
5. **Grid & Keyboard Ergonomics:**
   - Sticky table header (`position: sticky; top: 0`), compact row density, clear alignment of checkbox → shaded icon → bold filename + muted project subtitle.
   - Keyboard shortcuts: `Ctrl+K` Quick Jump, `Ctrl+A` highlight visible, `Space` toggle inclusion, `Delete` exclude from run (never deletes disk files), `Shift/Ctrl+Click` multi-row highlight, right-click context menu, `Esc` close popovers/drawers/modals.

---

## 6. Iconography, Notifications & Accessibility (`ui-ux-pro-max-skill`)

1. **Unified Vector Icons (Zero Raw UI Emojis):**
   - All navigation, toolbar, hero card, status banner, modal, and settings icons use crisp **1.75px stroke Lucide-style inline SVGs** (`aria-hidden="true"`).
2. **Non-Overlapping Notification Toast:**
   - Positioned at **bottom-left** above the sticky footer (`bottom: 68px; left: 24px`) as a frosted Apple pill. New toasts cleanly replace the previous toast so notifications never stack over toolbar buttons.
3. **WCAG 2.2 Compliance:**
   - High-visibility `2px solid var(--accent)` `:focus-visible` rings with `2px` offset on all interactive elements.
   - `scroll-padding-top: 64px; scroll-padding-bottom: 76px` (`Focus Not Obscured`).
   - `@media (prefers-reduced-motion: reduce)` disables transitions/animations cleanly.
   - Explicit `aria-label` on icon-only buttons, checkboxes, and select filters; `aria-haspopup="true"` + `aria-expanded` on filter popovers.

---

## 7. Complete Screen-by-Screen Parity Matrix (`RC-NMDC-UX-001` R01–R28)

| Guided Screen | Core User Flow | Preserved Advanced / Contract Options (Progressive Disclosure) |
|---|---|---|
| **1. Start** | Choose **Update Existing Index** vs. **Start Fresh Search**; select read-only source folders (`+ Add Folder`, tri-state header checkbox, Undo). | 4 KPI cards (dimmed in Fresh Search mode), collapsible **Project Portfolio & Approved vs. Proposed Breakdown**. |
| **2. Files** | Compact Action Bar + Recessed Vertical Filter Popovers + Active Filter Chips + Tri-State Header Checkbox + `Scan Selected`. | Right-click context menu, keyboard shortcuts, slide-over **File Inspector Drawer** (coverage, source folder, open file/folder), password-protected alert banner. |
| **3. Organize** | Left Fields rail (`+ New` 6-stage wizard, `Search Lists`) + Right Studio (`Fix Missing`, `All Documents`, `Visual Map & Tree`, `Excel Preview`). | Floating bulk action bar (`Assign`, `Blank is OK`), clickable distribution bars, drag-and-drop discipline reassignment, REV24 compact multi-rule table + conflict policy + Undo. |
| **4. Review** | Grouped Exceptions banner + `Changes to Approve` / `File Problems` segmented switch + **two-step `1. Save Choices` → `2. Approve Snapshot` gate**. | Side-by-side Compare drawer (`Accept`, `Hold`, `Remove`), `Accept All Ready` / `Hold Problem Files`, `PARSER_FIX_REPORTS` creation, manual missing-row report, `Retry After Fix`. |
| **5. Export** | 3-step guided export: `1. What to Include` → `2. Preview Excel` → `3. Save & Deliver` (New / Safe Update / Versioned Copy). | Target Excel inspector (`.xlsm` macro protection + remark column preservation), collapsible **Columns & Profiles**, collapsible **Capacity & Large-Workbook Split Consent** (`>65,530` links). |
| **History** | Filterable audit log (`All`, `Approval`, `Excel Export`, `Backup`, `Support Report`) + date filter + slide-over detail drawer. | **Compare Two Approved Versions** modal. |
| **Settings** | 6-tab Settings (`General & Theme`, `Folders & Locations`, `AI Support & Help`, `App Updates`, `Backups & Recovery`, `Advanced & Migration`). | Theme persistence, report/output folder pickers, health check & privacy-redacted support register, SHA-256 update verifier, backup retention (1–100) + restore/reset, legacy `.xlsm` migration preview. |

---

## 8. Implementation Mapping to Real V2 Application

| Real V2 File | Planned REV04.5 Upgrade |
|---|---|
| `v2/style.css` | Replace visual theme tokens with **Apple macOS Soft Graphite Dark + Light** palette, layered depth shadows, raised tactile buttons, recessed `.filter-bar`, vertical `.popover`, `.chip-bar`, resizable sidebar/drawer handles, bottom-left frosted `.toast-wrap`, `.ico` SVG styling, WCAG 2.2 `:focus-visible` & `prefers-reduced-motion`. |
| `v2/index.html` | Upgrade shell chrome to REV04.5 guided layout: `#sidebar-resizer`, `#drawer-resizer`, crisp Lucide-style inline SVGs in sidebar/topbar, `Quick Jump (Ctrl+K)`, `Need Help?`, bottom-left `#toasts`, and zero raw emojis while preserving all existing element IDs and ARIA landmarks. |
| `v2/app.js` & `v2/grid.js` | Wire drag-to-resize sidebar & drawer with `localStorage` persistence, `svgIcon()` helper, non-stacking bottom-left toast, Files top action bar + recessed vertical multi-select filter popovers (`Search in`, `Status`, `Group`) + active filter chips + Undo/Redo + **tri-state header checkbox acting on all filtered items (Option C)**, Quick Jump (`Ctrl+K`), and keep 100% of real HTTP/desktop API endpoints and Playwright E2E hooks passing. |
